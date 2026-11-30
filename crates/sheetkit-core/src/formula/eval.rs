//! Formula evaluation engine.
//!
//! Evaluates parsed formula ASTs against cell data provided through the
//! [`CellDataProvider`] trait. Supports arithmetic, comparison, string
//! concatenation, cell/range references, and built-in function calls.

use std::cmp::Reverse;
use std::collections::{BTreeMap, BinaryHeap, HashMap, HashSet};

use crate::cell::CellValue;
use crate::error::{Echo, Error, Result};
use crate::formula::ast::{
    BinaryOperator, CellReference, Expr, InlineStack, ReleaseOnDrop, UnaryOperator,
};
use crate::formula::budget::FormulaBudget;
use crate::formula::functions;
use crate::utils::cell_ref::{column_name_to_number, column_number_to_name};

/// How range reads are performed; selected per thread by tests.
#[cfg(test)]
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum RangeReadMode {
    /// The dense bodies kept in `functions::dense_reference`.
    Reference,
    /// Production behavior.
    Auto,
    /// Every position of every range is walked.
    Walk,
    /// The provider listing is used for every range.
    List,
    /// Production behavior, with every run of empty cells split into runs
    /// of one cell.
    SplitGaps,
}

#[cfg(test)]
thread_local! {
    static RANGE_READ_MODE: std::cell::Cell<RangeReadMode> =
        const { std::cell::Cell::new(RangeReadMode::Auto) };
}

/// Returns the range read mode of this thread.
#[cfg(test)]
pub(crate) fn range_read_mode() -> RangeReadMode {
    RANGE_READ_MODE.with(std::cell::Cell::get)
}

/// Runs `f` with `mode` as this thread's range read mode, restoring the
/// previous mode afterwards, also on panic.
#[cfg(test)]
pub(crate) fn with_range_read_mode<T>(mode: RangeReadMode, f: impl FnOnce() -> T) -> T {
    struct Restore(RangeReadMode);
    impl Drop for Restore {
        fn drop(&mut self) {
            RANGE_READ_MODE.with(|cell| cell.set(self.0));
        }
    }
    let _restore = Restore(RANGE_READ_MODE.with(|cell| cell.replace(mode)));
    f()
}

/// Inclusive 1-based rectangle of cells on one sheet.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct CellArea {
    /// First column.
    pub min_col: u32,
    /// First row.
    pub min_row: u32,
    /// Last column.
    pub max_col: u32,
    /// Last row.
    pub max_row: u32,
}

impl CellArea {
    /// Number of columns; 0 when `max_col < min_col`.
    pub fn width(&self) -> u64 {
        span(self.min_col, self.max_col)
    }

    /// Number of rows; 0 when `max_row < min_row`.
    pub fn height(&self) -> u64 {
        span(self.min_row, self.max_row)
    }

    /// Number of cells, `width * height`, saturating at `u64::MAX`. Sheet
    /// coordinates give at most 16,384 * 1,048,576.
    pub fn len(&self) -> u64 {
        self.width().saturating_mul(self.height())
    }

    /// Whether the area holds no cell.
    pub fn is_empty(&self) -> bool {
        self.len() == 0
    }

    /// Whether `(col, row)` lies inside the area.
    pub fn contains(&self, col: u32, row: u32) -> bool {
        (self.min_col..=self.max_col).contains(&col) && (self.min_row..=self.max_row).contains(&row)
    }
}

fn span(min: u32, max: u32) -> u64 {
    if max < min {
        0
    } else {
        u64::from(max - min) + 1
    }
}

/// What [`CellDataProvider::occupied_cells`] reports.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum OccupiedCells {
    /// The provider does not list cells; every position is read.
    Unsupported,
    /// The listed positions are every cell that can read as a value.
    Listed,
}

/// Provides cell data for formula evaluation.
pub trait CellDataProvider {
    /// Return the cell value at the given (1-based) column and row on `sheet`.
    fn get_cell(&self, sheet: &str, col: u32, row: u32) -> CellValue;
    /// Return the name of the sheet that owns the formula being evaluated.
    fn current_sheet(&self) -> &str;
    /// Append to `out`, in row-major order (row, then column), the
    /// `(col, row)` of every cell in `area` on `sheet` that can read as
    /// anything other than [`CellValue::Empty`], and return
    /// [`OccupiedCells::Listed`]. A position not appended must read as
    /// `Empty` and must not hold a formula; extra positions are allowed.
    /// Grow `out` with `try_reserve` and return an error when allocation
    /// fails.
    ///
    /// Range reads larger than a few thousand cells then read only the
    /// listed cells, so a whole-column or whole-sheet range costs time and
    /// memory in proportion to its values. The default returns
    /// [`OccupiedCells::Unsupported`], and the evaluator reads every
    /// position of the area: a whole-sheet range is then 17,179,869,184
    /// calls to [`get_cell`](Self::get_cell).
    fn occupied_cells(
        &self,
        sheet: &str,
        area: CellArea,
        out: &mut Vec<(u32, u32)>,
    ) -> Result<OccupiedCells> {
        let _ = (sheet, area, out);
        Ok(OccupiedCells::Unsupported)
    }
}

/// In-memory snapshot of cell data, decoupled from any Workbook borrow.
pub struct CellSnapshot {
    /// Values by sheet, then by `(row, col)`.
    cells: HashMap<String, BTreeMap<(u32, u32), CellValue>>,
    current_sheet: String,
}

impl CellSnapshot {
    /// Create a new empty snapshot with the given current-sheet context.
    pub fn new(current_sheet: String) -> Self {
        Self {
            cells: HashMap::new(),
            current_sheet,
        }
    }

    /// Insert a cell value into the snapshot.
    pub fn set_cell(&mut self, sheet: &str, col: u32, row: u32, value: CellValue) {
        match self.cells.get_mut(sheet) {
            Some(cells) => {
                cells.insert((row, col), value);
            }
            None => {
                self.cells
                    .entry(sheet.to_string())
                    .or_default()
                    .insert((row, col), value);
            }
        }
    }

    /// Change the current-sheet context used for unqualified cell references.
    pub fn set_current_sheet(&mut self, sheet: &str) {
        self.current_sheet = sheet.to_string();
    }
}

impl CellDataProvider for CellSnapshot {
    fn get_cell(&self, sheet: &str, col: u32, row: u32) -> CellValue {
        self.cells
            .get(sheet)
            .and_then(|cells| cells.get(&(row, col)))
            .cloned()
            .unwrap_or(CellValue::Empty)
    }

    fn current_sheet(&self) -> &str {
        &self.current_sheet
    }

    fn occupied_cells(
        &self,
        sheet: &str,
        area: CellArea,
        out: &mut Vec<(u32, u32)>,
    ) -> Result<OccupiedCells> {
        let Some(cells) = self.cells.get(sheet) else {
            return Ok(OccupiedCells::Listed);
        };
        if area.is_empty() {
            return Ok(OccupiedCells::Listed);
        }
        let last = (area.max_row, area.max_col);
        let mut from = (area.min_row, area.min_col);
        // Each seek skips the columns of a row outside the area, so the walk
        // costs the listed cells plus one seek per row they span.
        'seek: loop {
            for (&(row, col), _) in cells.range(from..=last) {
                if col < area.min_col {
                    from = (row, area.min_col);
                    continue 'seek;
                }
                if col > area.max_col {
                    if row == area.max_row {
                        break 'seek;
                    }
                    from = (row + 1, area.min_col);
                    continue 'seek;
                }
                out.try_reserve(1).map_err(|_| range_allocation_error())?;
                out.push((col, row));
            }
            break;
        }
        Ok(OccupiedCells::Listed)
    }
}

/// Evaluate a parsed formula expression against the given cell data provider.
pub fn evaluate(expr: &Expr, provider: &dyn CellDataProvider) -> Result<CellValue> {
    let mut evaluator = Evaluator::new(provider);
    evaluator.eval_expr(expr)
}

/// Ranges up to this area are read position by position; larger ones read
/// the provider's listing of occupied cells. A speed choice, not a limit:
/// on filled ranges of a few thousand cells, walking is faster than listing
/// and then reading each listed cell.
const DENSE_WALK_MAX_AREA: u64 = 65_536;

/// The value of every position a [`RangeView`] does not hold.
pub(crate) static EMPTY_CELL: CellValue = CellValue::Empty;

pub(crate) fn range_allocation_error() -> Error {
    Error::Internal("formula range allocation failed".to_string())
}

/// Whether runs of empty cells are split into runs of one cell, so that
/// tests check gap arithmetic against per-position handling.
pub(crate) fn split_gaps() -> bool {
    #[cfg(test)]
    {
        range_read_mode() == RangeReadMode::SplitGaps
    }
    #[cfg(not(test))]
    {
        false
    }
}

/// Receives the non-empty values of one range read in row-major order.
pub(crate) trait RangeSink {
    /// Accepts the value at `offset`, the row-major position in the area.
    fn accept(&mut self, offset: u64, value: CellValue) -> Result<()>;

    /// Prepares for about `additional` more values; a hint only.
    fn reserve(&mut self, additional: usize) -> Result<()> {
        let _ = additional;
        Ok(())
    }
}

/// The non-empty cells of one rectangle; every other position reads as
/// [`CellValue::Empty`].
pub(crate) struct RangeView {
    area: CellArea,
    /// Row-major offsets, strictly increasing, with values that are never
    /// `Empty`.
    entries: Vec<(u64, CellValue)>,
}

/// One step of a walk over a [`RangeView`]. Indices count the positions
/// of the walk, not offsets in the area.
pub(crate) enum Run<'v> {
    /// A non-empty value at walk index `index`.
    Value { index: u64, value: &'v CellValue },
    /// A run of empty positions.
    Empty,
}

impl RangeView {
    fn new(area: CellArea) -> Self {
        Self {
            area,
            entries: Vec::new(),
        }
    }

    /// A one-position view holding `value`, for arguments that are not
    /// ranges.
    pub(crate) fn single(value: CellValue) -> Self {
        let mut view = Self::new(CellArea {
            min_col: 1,
            min_row: 1,
            max_col: 1,
            max_row: 1,
        });
        if !matches!(value, CellValue::Empty) {
            view.entries.push((0, value));
        }
        view
    }

    /// Number of positions, empty ones included.
    pub(crate) fn len(&self) -> u64 {
        self.area.len()
    }

    /// Number of non-empty positions.
    pub(crate) fn non_empty_count(&self) -> u64 {
        self.entries.len() as u64
    }

    /// The value at `offset`, or `Empty` when the view holds none.
    pub(crate) fn get(&self, offset: u64) -> &CellValue {
        match self.entries.binary_search_by_key(&offset, |entry| entry.0) {
            Ok(index) => &self.entries[index].1,
            Err(_) => &EMPTY_CELL,
        }
    }

    /// The non-empty values with their offsets, in row-major order.
    pub(crate) fn non_empty(&self) -> impl Iterator<Item = (u64, &CellValue)> {
        self.entries.iter().map(|(offset, value)| (*offset, value))
    }

    /// The non-empty values with their offsets, in row-major order.
    pub(crate) fn entries(&self) -> &[(u64, CellValue)] {
        &self.entries
    }

    /// Walks every position of the view in row-major order.
    pub(crate) fn runs(&self) -> StridedRuns<'_> {
        self.runs_in(0, self.len(), 1)
    }

    /// Walks the positions `from`, `from + step`, ... below `to`; walk
    /// index `k` is offset `from + k * step`. `step` must not be 0.
    pub(crate) fn runs_in(&self, from: u64, to: u64, step: u64) -> StridedRuns<'_> {
        let step = step.max(1);
        let count = if to > from {
            (to - from - 1) / step + 1
        } else {
            0
        };
        let cursor = self.entries.partition_point(|entry| entry.0 < from);
        StridedRuns {
            entries: &self.entries,
            cursor,
            from,
            step,
            count,
            next: 0,
            split: split_gaps(),
        }
    }
}

impl RangeSink for RangeView {
    #[inline(always)]
    fn accept(&mut self, offset: u64, value: CellValue) -> Result<()> {
        if self.entries.len() == self.entries.capacity() {
            self.entries
                .try_reserve(1)
                .map_err(|_| range_allocation_error())?;
        }
        self.entries.push((offset, value));
        Ok(())
    }

    fn reserve(&mut self, additional: usize) -> Result<()> {
        self.entries
            .try_reserve(additional)
            .map_err(|_| range_allocation_error())
    }
}

/// Iterator of [`RangeView::runs_in`].
pub(crate) struct StridedRuns<'v> {
    entries: &'v [(u64, CellValue)],
    cursor: usize,
    from: u64,
    step: u64,
    count: u64,
    next: u64,
    split: bool,
}

impl<'v> Iterator for StridedRuns<'v> {
    type Item = Run<'v>;

    fn next(&mut self) -> Option<Run<'v>> {
        if self.next >= self.count {
            return None;
        }
        let position = self.from + self.next * self.step;
        while self
            .entries
            .get(self.cursor)
            .is_some_and(|entry| entry.0 < position)
        {
            self.cursor += 1;
        }
        // The first walk index at or after the next entry: the entry itself
        // when it lies on the walk, otherwise the end of an empty run.
        let hit = match self.entries.get(self.cursor) {
            Some((offset, _)) if *offset == position => self.next,
            Some((offset, _)) if self.step == 1 => (offset - self.from).min(self.count),
            Some((offset, _)) => (offset - self.from).div_ceil(self.step).min(self.count),
            None => self.count,
        };
        if hit == self.next {
            let value = &self.entries[self.cursor].1;
            self.cursor += 1;
            self.next += 1;
            return Some(Run::Value { index: hit, value });
        }
        let len = if self.split { 1 } else { hit - self.next };
        self.next += len;
        Some(Run::Empty)
    }
}

/// Keeps the numbers of a range for aggregates, and its first error value.
struct NumberSink<'n> {
    nums: &'n mut Vec<f64>,
    error: Option<String>,
}

impl RangeSink for NumberSink<'_> {
    #[inline(always)]
    fn accept(&mut self, _offset: u64, value: CellValue) -> Result<()> {
        if self.error.is_some() {
            return Ok(());
        }
        if let CellValue::Error(error) = value {
            self.error = Some(error);
            return Ok(());
        }
        if let Some(n) = reference_number(&value) {
            if self.nums.len() == self.nums.capacity() {
                self.nums
                    .try_reserve(1)
                    .map_err(|_| range_allocation_error())?;
            }
            self.nums.push(n);
        }
        Ok(())
    }

    fn reserve(&mut self, additional: usize) -> Result<()> {
        self.nums
            .try_reserve(additional)
            .map_err(|_| range_allocation_error())
    }
}

/// Counts the numeric values of a range.
pub(crate) struct CountNumbersSink(pub(crate) u64);

impl RangeSink for CountNumbersSink {
    fn accept(&mut self, _offset: u64, value: CellValue) -> Result<()> {
        self.0 += u64::from(reference_number(&value).is_some());
        Ok(())
    }
}

/// Keeps the value at one position of a range, if any.
struct CellAtSink {
    offset: Option<u64>,
    value: Option<CellValue>,
}

impl RangeSink for CellAtSink {
    fn accept(&mut self, offset: u64, value: CellValue) -> Result<()> {
        if self.offset == Some(offset) {
            self.value = Some(value);
        }
        Ok(())
    }
}

/// How a function parameter reads a range given where one value is
/// expected, in a formula that belongs to a cell.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum ScalarRange {
    /// The cell in the formula's row (one column) or column (one row), or
    /// both for a rectangle; #VALUE! when there is none (implicit
    /// intersection).
    Intersect,
    /// The top-left cell (N and T).
    FirstCell,
    /// #VALUE! unless the range is one cell (Analysis ToolPak functions).
    Reject,
}

/// Ceiling of the weighted native recursion of one evaluation.
///
/// Evaluation recurses on the native stack through a fixed set of frames:
/// [`Evaluator::eval_expr`], a function body, an operator walk, the
/// evaluation of a binary node's right operand, and the read of a cell
/// whose formula is evaluated next, directly or inside a range. While one
/// of those frames is active its weight below counts toward the ceiling,
/// so the sum bounds the stack the evaluation uses; a frame that would
/// pass the ceiling fails with the evaluation nesting-depth error instead
/// of being entered.
///
/// On WebAssembly that stack is the JavaScript engine's, which a page
/// cannot size and which is small in some Web Workers. The weights are the
/// measured stack of each frame in a Playwright WebKit module Web Worker,
/// the smallest stack measured together with Safari's, in units of about
/// 1/3,050 of the stack free there; 2,600 admits 127 nested calls of the
/// costliest function measured with room to spare. A manual check in
/// Safari 27.2 found the worst admitted input measured at 78% of a module
/// worker's stack. Elsewhere the ceiling is `u64::MAX`, which the
/// saturating sum never exceeds, so native evaluation keeps only its other
/// limits.
#[cfg(target_family = "wasm")]
const NATIVE_RECURSION_LIMIT: u64 = 2_600;
/// See the WebAssembly definition.
#[cfg(not(target_family = "wasm"))]
const NATIVE_RECURSION_LIMIT: u64 = u64::MAX;

/// Weight of an [`Evaluator::eval_expr`] frame.
const EXPR_FRAME_WEIGHT: u64 = 8;
/// Weight of a function body evaluating its arguments.
const FUNCTION_FRAME_WEIGHT: u64 = 12;
/// Weight of the walk of a parenthesized, unary, or binary node.
const OPERATOR_FRAME_WEIGHT: u64 = 10;
/// Weight of the evaluation of a binary node's right operand.
const RIGHT_OPERAND_FRAME_WEIGHT: u64 = 9;
/// Weight of a cell reference whose formula is evaluated.
const CELL_REFERENCE_FRAME_WEIGHT: u64 = 9;
/// Weight of a range read whose cell's formula is evaluated.
const RANGE_CELL_FRAME_WEIGHT: u64 = 20;

/// What [`Evaluator::enter_cell`] replaced to evaluate a referenced formula.
struct CellContext {
    /// The native recursion weight charged for the cell.
    weight: u64,
    sheet: String,
    col: u32,
    row: u32,
    sheet_override: Option<String>,
    position: (u32, u32),
    in_cell: bool,
}

/// A cell read by [`Evaluator::enter_cell`]: its value, or its formula to
/// evaluate.
enum CellEntry {
    Value(CellValue),
    Formula(ReleaseOnDrop<Expr>),
}

/// Stateful evaluator that tracks recursion depth and circular references.
///
/// Unqualified references resolve against the evaluator's current sheet. That
/// is the provider's sheet for the top-level formula and the owning sheet of
/// any referenced formula cell while that cell's formula is being evaluated.
///
/// A range where one value is expected reads its first cell when the formula
/// has no cell. Once a position is set it reads the cell in the formula's
/// row or column (implicit intersection), or #VALUE! when there is none;
/// N and T read the first cell, and Analysis ToolPak functions give
/// #VALUE! for a range of more than one cell.
pub struct Evaluator<'a> {
    provider: &'a dyn CellDataProvider,
    eval_stack: HashSet<(String, u32, u32)>,
    depth: usize,
    position: (u32, u32),
    /// Whether `position` is the cell of the formula being evaluated.
    in_cell: bool,
    /// The depth of the direct arguments of the function being called, and
    /// how a range there reads.
    direct_ranges: (usize, ScalarRange),
    /// Whether a direct argument of the function being called was a range
    /// it rejects.
    rejected_range: bool,
    sheet_override: Option<String>,
    /// What each referenced formula being evaluated replaced: its cell,
    /// and the sheet override, position, and `in_cell` to restore.
    cell_contexts: Vec<CellContext>,
    /// Weighted native recursion of the evaluation; see
    /// [`NATIVE_RECURSION_LIMIT`].
    native_depth: u64,
    /// The ceiling of `native_depth`.
    native_limit: u64,
    /// The evaluator's own budget, or the calculation's, borrowed so that no
    /// counter has to be cloned. Never cloned into an owned copy.
    budget: std::borrow::Cow<'a, FormulaBudget>,
}

impl<'a> Evaluator<'a> {
    /// Create a new evaluator backed by the given data provider.
    pub fn new(provider: &'a dyn CellDataProvider) -> Self {
        Self::with_budget(provider, FormulaBudget::secure_calculation())
    }

    /// Create an evaluator that shares an existing calculation budget.
    pub fn with_budget(provider: &'a dyn CellDataProvider, budget: FormulaBudget) -> Self {
        Self::with_budget_holder(provider, std::borrow::Cow::Owned(budget))
    }

    /// Create an evaluator that charges `budget` itself, the budget that the
    /// calculation and its cell provider charge too.
    pub(crate) fn with_shared_budget(
        provider: &'a dyn CellDataProvider,
        budget: &'a FormulaBudget,
    ) -> Self {
        Self::with_budget_holder(provider, std::borrow::Cow::Borrowed(budget))
    }

    fn with_budget_holder(
        provider: &'a dyn CellDataProvider,
        budget: std::borrow::Cow<'a, FormulaBudget>,
    ) -> Self {
        Self {
            provider,
            eval_stack: HashSet::new(),
            depth: 0,
            position: (1, 1),
            in_cell: false,
            direct_ranges: (0, ScalarRange::Intersect),
            rejected_range: false,
            sheet_override: None,
            cell_contexts: Vec::new(),
            native_depth: 0,
            native_limit: NATIVE_RECURSION_LIMIT,
            budget,
        }
    }

    /// Returns the evaluator with `limit` as the ceiling of its weighted
    /// native recursion instead of [`NATIVE_RECURSION_LIMIT`].
    #[cfg(test)]
    pub(crate) fn with_native_recursion_limit(mut self, limit: u64) -> Self {
        self.native_limit = limit;
        self
    }

    /// Adds `weight` to the weighted native recursion before evaluation
    /// re-enters itself, failing when the sum would pass the ceiling.
    #[inline]
    fn enter_native(&mut self, weight: u64) -> Result<()> {
        let observed = self.native_depth.saturating_add(weight);
        self.budget
            .check_native_recursion(self.native_limit, observed)?;
        self.native_depth = observed;
        Ok(())
    }

    /// Removes the `weight` that [`enter_native`](Self::enter_native) added.
    #[inline]
    fn leave_native(&mut self, weight: u64) {
        self.native_depth = self.native_depth.saturating_sub(weight);
    }

    /// Set the 1-based `(column, row)` coordinate of the formula being evaluated.
    ///
    /// From then on a range where one value is expected reads the cell of
    /// that row or column (implicit intersection).
    pub fn set_position(&mut self, col: u32, row: u32) {
        self.position = (col, row);
        self.in_cell = true;
    }

    /// Return the 1-based `(column, row)` coordinate of the formula being evaluated.
    pub fn position(&self) -> (u32, u32) {
        self.position
    }

    /// Evaluate an AST expression node.
    pub fn eval_expr(&mut self, expr: &Expr) -> Result<CellValue> {
        self.enter()?;
        if let Err(error) = self.enter_native(EXPR_FRAME_WEIGHT) {
            self.depth -= 1;
            return Err(error);
        }
        let result = self
            .eval_inner(expr)
            .and_then(|value| self.charge_output(value));
        self.leave_native(EXPR_FRAME_WEIGHT);
        self.depth -= 1;
        result
    }

    /// Charges one evaluation step and enters one level deeper, failing at
    /// the recursion limit with the depth unchanged.
    #[inline]
    fn enter(&mut self) -> Result<()> {
        self.budget.charge_evaluation_steps(1)?;
        self.depth += 1;
        if let Err(error) = self.budget.check_evaluation_depth(self.depth as u64) {
            self.depth -= 1;
            return Err(error);
        }
        Ok(())
    }

    /// Charges the text that `value`, the result of one evaluated node,
    /// holds and returns it.
    #[inline]
    fn charge_output(&self, value: CellValue) -> Result<CellValue> {
        let output_bytes = match &value {
            CellValue::String(value) | CellValue::Error(value) => value.len() as u64,
            CellValue::RichString(runs) => runs
                .iter()
                .map(|run| run.text.len() as u64)
                .fold(0_u64, u64::saturating_add),
            _ => 0,
        };
        self.budget.charge_output_bytes(output_bytes)?;
        Ok(value)
    }

    /// Evaluate a single argument expression at `index`, returning an error if
    /// the index is out of bounds.
    pub fn eval_arg(&mut self, args: &[Expr], index: usize) -> Result<CellValue> {
        if index >= args.len() {
            return Err(Error::FormulaError(format!(
                "missing argument at index {index}"
            )));
        }
        self.eval_expr(&args[index])
    }

    /// Collect numeric values for aggregate functions such as SUM or AVERAGE.
    ///
    /// Reference arguments (ranges and single-cell references) contribute only
    /// numeric cells (see [`reference_number`]); empty, boolean, and text cells
    /// are skipped, and an error cell aborts with that error once every cell
    /// of its range has been read. Other arguments are direct values and use
    /// [`coerce_to_number`], so `TRUE` counts as 1 and numeric text is
    /// parsed.
    ///
    /// Inlined into the aggregate functions, so that an argument nesting
    /// another aggregate recurses through one frame fewer.
    #[inline(always)]
    pub fn collect_numbers(&mut self, args: &[Expr]) -> Result<Vec<f64>> {
        #[cfg(test)]
        if range_read_mode() == RangeReadMode::Reference {
            return functions::dense_reference::collect_numbers(self, args);
        }
        let mut nums = Vec::new();
        for arg in args {
            match arg {
                Expr::Range { start, end } => {
                    let mut sink = NumberSink {
                        nums: &mut nums,
                        error: None,
                    };
                    self.read_range_into(start, end, &mut sink)?;
                    if let Some(error) = sink.error {
                        return Err(Error::FormulaError(error));
                    }
                }
                Expr::CellRef(_) => {
                    let v = self.eval_expr(arg)?;
                    if let CellValue::Error(error) = v {
                        return Err(Error::FormulaError(error));
                    }
                    if let Some(n) = reference_number(&v) {
                        nums.push(n);
                    }
                }
                _ => {
                    let v = self.eval_expr(arg)?;
                    nums.push(coerce_to_number(&v)?);
                }
            }
        }
        Ok(nums)
    }

    /// Flatten all arguments into a Vec of CellValues, expanding ranges.
    ///
    /// Every range is materialized with [`expand_range`](Self::expand_range);
    /// the evaluator's own functions read ranges without it.
    pub fn flatten_args_to_values(&mut self, args: &[Expr]) -> Result<Vec<CellValue>> {
        let mut values = Vec::new();
        for arg in args {
            match arg {
                Expr::Range { start, end } => {
                    values.extend(self.expand_range(start, end)?);
                }
                _ => {
                    values.push(self.eval_expr(arg)?);
                }
            }
        }
        Ok(values)
    }

    /// Expand a rectangular cell range into individual CellValues (row-major).
    ///
    /// The range area is charged to `operation_range_cells` and
    /// `size_of::<CellValue>()` bytes per cell to the formula's
    /// `per_formula_read_bytes` window before anything is allocated.
    /// Memory and time grow with the area, empty cells included; under
    /// trusted limits an area larger than memory fails with "formula range
    /// allocation failed" where the allocator reports it. The evaluator's
    /// own functions read ranges over occupied cells instead.
    pub fn expand_range(
        &mut self,
        start: &CellReference,
        end: &CellReference,
    ) -> Result<Vec<CellValue>> {
        let sheet = match start.sheet.as_deref() {
            Some(sheet) => sheet.to_string(),
            None => self.current_sheet().to_string(),
        };
        let start_col = column_name_to_number(&start.col)?;
        let end_col = column_name_to_number(&end.col)?;
        let start_row = start.row;
        let end_row = end.row;
        let min_col = start_col.min(end_col);
        let max_col = start_col.max(end_col);
        let min_row = start_row.min(end_row);
        let max_row = start_row.max(end_row);
        let width = u64::from(max_col - min_col)
            .checked_add(1)
            .ok_or_else(|| Error::Internal("formula range width overflow".to_string()))?;
        let height = u64::from(max_row - min_row)
            .checked_add(1)
            .ok_or_else(|| Error::Internal("formula range height overflow".to_string()))?;
        let area = width.saturating_mul(height);
        self.budget.charge_range_cells(area)?;
        self.budget
            .charge_formula_read_bytes(area.saturating_mul(CELL_VALUE_SLOT_BYTES))?;
        let mut values = Vec::new();
        let capacity = usize::try_from(area)
            .map_err(|_| Error::Internal("formula range capacity overflow".to_string()))?;
        values
            .try_reserve_exact(capacity)
            .map_err(|_| Error::Internal("formula range allocation failed".to_string()))?;
        for r in min_row..=max_row {
            for c in min_col..=max_col {
                values.push(self.resolve_cell(&sheet, c, r, RANGE_CELL_FRAME_WEIGHT)?);
            }
        }
        Ok(values)
    }

    /// Read a range with the bounds checks, error texts and up-front charges
    /// of [`expand_range`](Self::expand_range), then pass its non-empty
    /// values to `sink` in row-major order. Every cell that can hold a value
    /// is resolved, formulas included; positions the provider does not list
    /// are skipped, which is exact because they read as `Empty` without side
    /// effects.
    #[inline(never)]
    pub(crate) fn read_range_into<S: RangeSink>(
        &mut self,
        start: &CellReference,
        end: &CellReference,
        sink: &mut S,
    ) -> Result<CellArea> {
        let sheet = match start.sheet.as_deref() {
            Some(sheet) => sheet.to_string(),
            None => self.current_sheet().to_string(),
        };
        let start_col = column_name_to_number(&start.col)?;
        let end_col = column_name_to_number(&end.col)?;
        let start_row = start.row;
        let end_row = end.row;
        let min_col = start_col.min(end_col);
        let max_col = start_col.max(end_col);
        let min_row = start_row.min(end_row);
        let max_row = start_row.max(end_row);
        let width = u64::from(max_col - min_col)
            .checked_add(1)
            .ok_or_else(|| Error::Internal("formula range width overflow".to_string()))?;
        let height = u64::from(max_row - min_row)
            .checked_add(1)
            .ok_or_else(|| Error::Internal("formula range height overflow".to_string()))?;
        let area = width.saturating_mul(height);
        self.budget.charge_range_cells(area)?;
        self.budget
            .charge_formula_read_bytes(area.saturating_mul(CELL_VALUE_SLOT_BYTES))?;
        let cells = CellArea {
            min_col,
            min_row,
            max_col,
            max_row,
        };

        let mut list = area > DENSE_WALK_MAX_AREA;
        #[cfg(test)]
        match range_read_mode() {
            RangeReadMode::Walk => list = false,
            RangeReadMode::List => list = true,
            _ => {}
        }
        let mut positions = Vec::new();
        if list {
            match self.provider.occupied_cells(&sheet, cells, &mut positions) {
                Ok(OccupiedCells::Listed) => {}
                Ok(OccupiedCells::Unsupported) => list = false,
                Err(_) => return Err(range_allocation_error()),
            }
        }

        if !list {
            // At most the dense-walk area, so a large unlisted range does not
            // reserve memory in proportion to its area.
            sink.reserve(usize::try_from(area.min(DENSE_WALK_MAX_AREA)).unwrap_or(0))?;
            let mut offset = 0_u64;
            for row in min_row..=max_row {
                for col in min_col..=max_col {
                    let value = self.resolve_cell(&sheet, col, row, RANGE_CELL_FRAME_WEIGHT)?;
                    if !matches!(value, CellValue::Empty) {
                        sink.accept(offset, value)?;
                    }
                    offset += 1;
                }
            }
            return Ok(cells);
        }

        // A listing from another provider may be out of order, repeat
        // positions or leave the area; offsets must be strictly increasing.
        let ordered = positions
            .windows(2)
            .all(|pair| (pair[0].1, pair[0].0) < (pair[1].1, pair[1].0));
        if !ordered || !positions.iter().all(|&(col, row)| cells.contains(col, row)) {
            positions.retain(|&(col, row)| cells.contains(col, row));
            positions.sort_unstable_by_key(|&(col, row)| (row, col));
            positions.dedup();
        }
        sink.reserve(positions.len())?;
        for (col, row) in positions {
            let value = self.resolve_cell(&sheet, col, row, RANGE_CELL_FRAME_WEIGHT)?;
            if !matches!(value, CellValue::Empty) {
                let offset = u64::from(row - min_row) * width + u64::from(col - min_col);
                sink.accept(offset, value)?;
            }
        }
        Ok(cells)
    }

    /// Read a range like [`read_range_into`](Self::read_range_into) and keep
    /// its non-empty values.
    pub(crate) fn read_range(
        &mut self,
        start: &CellReference,
        end: &CellReference,
    ) -> Result<RangeView> {
        let mut view = RangeView::new(CellArea {
            min_col: 1,
            min_row: 1,
            max_col: 1,
            max_row: 1,
        });
        view.area = self.read_range_into(start, end, &mut view)?;
        Ok(view)
    }

    /// Charge `unit` of matching work `times` times, as that many calls of
    /// [`charge_match_work`](Self::charge_match_work) for each amount would.
    pub(crate) fn charge_match_work_repeated(&self, unit: &[u64], times: u64) -> Result<()> {
        self.budget.charge_match_work_repeated(unit, times)
    }

    /// Return the sheet that unqualified references currently resolve against.
    pub fn current_sheet(&self) -> &str {
        self.sheet_override
            .as_deref()
            .unwrap_or_else(|| self.provider.current_sheet())
    }

    /// Charge wildcard or criteria matching work before performing it.
    pub fn charge_match_work(&self, amount: u64) -> Result<()> {
        self.budget.charge_match_work(amount)
    }

    /// Charge analytically known loop or helper work before executing it.
    pub fn charge_evaluation_work(&self, amount: u64) -> Result<()> {
        self.budget.charge_evaluation_steps(amount)
    }

    /// Check a text value of `amount` bytes before building it, against
    /// `per_formula_output_bytes` and the bytes left in
    /// `operation_output_bytes`. Nothing is charged; the finished value is
    /// charged when its expression returns.
    pub fn check_output_bytes(&self, amount: u64) -> Result<()> {
        self.budget.check_output_bytes(amount)
    }

    // -- Private helpers --

    /// Evaluates `expr` for [`eval_expr`](Self::eval_expr), its only caller,
    /// into which it is inlined so that a nested function call costs one
    /// evaluator frame.
    #[inline(always)]
    fn eval_inner(&mut self, expr: &Expr) -> Result<CellValue> {
        match expr {
            Expr::Number(n) => Ok(CellValue::Number(*n)),
            Expr::String(s) => Ok(CellValue::String(s.clone())),
            Expr::Bool(b) => Ok(CellValue::Bool(*b)),
            Expr::Error(e) => Ok(CellValue::Error(e.clone())),
            Expr::Missing => Ok(CellValue::Empty),
            Expr::CellRef(cell_ref) => self.eval_cell_ref(cell_ref),
            Expr::Range { start, end } => {
                #[cfg(test)]
                if range_read_mode() == RangeReadMode::Reference {
                    return functions::dense_reference::scalar_range(self, start, end);
                }
                self.range_as_value(start, end)
            }
            Expr::Paren(inner) => self.eval_operators(expr, inner),
            Expr::BinaryOp { left, .. } => self.eval_operators(expr, left),
            Expr::UnaryOp { operand, .. } => self.eval_operators(expr, operand),
            Expr::Function { name, args } => self.eval_function(name, args),
        }
    }

    /// Evaluates the parenthesized, unary, or binary `root`, whose step and
    /// depth [`eval_expr`](Self::eval_expr) has charged, with `first` its
    /// inner expression, operand, or left operand.
    ///
    /// Recursing into `first` would cost native stack per operator, which
    /// a long `1+1+...` chain or a deep `-(-(...))` turns into thousands of
    /// frames. The run of nested operators through `first` is walked in a
    /// loop instead, with every charge, depth, and error of the recursive
    /// walk in the same order: each operator on the way down is charged
    /// like `eval_expr`, the innermost non-operator is evaluated, and then,
    /// from the innermost operator outward, each right operand is evaluated
    /// and the operator applied. On an error the depth is restored to that
    /// of `root`. Kept out of line so that the frame of `eval_expr`, which
    /// every nested function call repeats, stays small.
    #[inline(never)]
    fn eval_operators(&mut self, root: &Expr, first: &Expr) -> Result<CellValue> {
        self.enter_native(OPERATOR_FRAME_WEIGHT)?;
        let depth = self.depth;
        let result = self.eval_operator_run(root, first);
        if result.is_err() {
            self.depth = depth;
        }
        self.leave_native(OPERATOR_FRAME_WEIGHT);
        result
    }

    /// The walk of [`eval_operators`](Self::eval_operators), leaving the
    /// depth unspecified on an error.
    fn eval_operator_run(&mut self, root: &Expr, first: &Expr) -> Result<CellValue> {
        let mut operators = InlineStack::new(root);
        let mut operand = first;
        while let Some(inner) = first_operand(operand) {
            self.enter()?;
            operators.push(operand);
            operand = inner;
        }
        let mut value = self.eval_expr(operand)?;
        while let Some(operator) = operators.pop() {
            value = self.apply_operator(operator, value)?;
            value = self.charge_output(value)?;
            self.depth -= 1;
        }
        self.apply_operator(root, value)
    }

    /// The value of `operator` given the value of its first operand: the
    /// value itself for parentheses, the unary result, or the binary result
    /// after evaluating the right operand. A right operand that is itself a
    /// parenthesized, unary, or binary node is charged like
    /// [`eval_expr`](Self::eval_expr) and walked directly, so nesting on the
    /// right does not repeat the frame of `eval_expr` per level.
    fn apply_operator(&mut self, operator: &Expr, first: CellValue) -> Result<CellValue> {
        match operator {
            Expr::BinaryOp { op, right, .. } => {
                self.enter_native(RIGHT_OPERAND_FRAME_WEIGHT)?;
                let rhs = self.eval_right_operand(right);
                self.leave_native(RIGHT_OPERAND_FRAME_WEIGHT);
                self.apply_binary(*op, first, rhs?)
            }
            Expr::UnaryOp { op, .. } => apply_unary(*op, first),
            _ => Ok(first),
        }
    }

    /// Evaluates the right operand of a binary node for
    /// [`apply_operator`](Self::apply_operator).
    #[inline(always)]
    fn eval_right_operand(&mut self, right: &Expr) -> Result<CellValue> {
        match first_operand(right) {
            Some(inner) => {
                self.enter()?;
                let result = self
                    .eval_operators(right, inner)
                    .and_then(|value| self.charge_output(value));
                self.depth -= 1;
                result
            }
            None => self.eval_expr(right),
        }
    }

    /// Kept out of line so that the frame of [`eval_expr`](Self::eval_expr)
    /// stays small.
    #[inline(never)]
    fn eval_cell_ref(&mut self, cell_ref: &CellReference) -> Result<CellValue> {
        let sheet = cell_ref
            .sheet
            .as_deref()
            .unwrap_or_else(|| self.current_sheet())
            .to_string();
        let col = column_name_to_number(&cell_ref.col)?;
        let row = cell_ref.row;
        self.resolve_cell(&sheet, col, row, CELL_REFERENCE_FRAME_WEIGHT)
    }

    /// A range where one value is expected: every cell is resolved, with the
    /// charges of any range read, then the cell that
    /// [`scalar_range_offset`](Self::scalar_range_offset) picks is returned
    /// (`Empty` when blank), or #VALUE! when it picks none. Kept out of line
    /// so that the range read does not grow the frame of every expression
    /// evaluation.
    #[inline(never)]
    fn range_as_value(&mut self, start: &CellReference, end: &CellReference) -> Result<CellValue> {
        let offset = range_area(start, end).and_then(|area| self.scalar_range_offset(area));
        let mut sink = CellAtSink {
            offset,
            value: None,
        };
        self.read_range_into(start, end, &mut sink)?;
        Ok(match offset {
            Some(_) => sink.value.unwrap_or(CellValue::Empty),
            None => CellValue::Error("#VALUE!".to_string()),
        })
    }

    /// The row-major offset in `area` of the cell that a range evaluated as
    /// one value reads, or `None` for #VALUE!. Without a formula cell this is
    /// the first cell; otherwise [`ScalarRange`] of the function whose direct
    /// argument the range is, and implicit intersection anywhere else. A
    /// rejected range makes that function's result #VALUE!.
    pub(crate) fn scalar_range_offset(&mut self, area: CellArea) -> Option<u64> {
        if !self.in_cell || area.len() == 1 {
            return Some(0);
        }
        let mode = if self.direct_ranges.0 == self.depth {
            self.direct_ranges.1
        } else {
            ScalarRange::Intersect
        };
        match mode {
            ScalarRange::FirstCell => Some(0),
            ScalarRange::Reject => {
                self.rejected_range = true;
                None
            }
            ScalarRange::Intersect => {
                let (col, row) = self.position;
                let col_offset = if area.width() == 1 {
                    0
                } else if (area.min_col..=area.max_col).contains(&col) {
                    u64::from(col - area.min_col)
                } else {
                    return None;
                };
                let row_offset = if area.height() == 1 {
                    0
                } else if (area.min_row..=area.max_row).contains(&row) {
                    u64::from(row - area.min_row)
                } else {
                    return None;
                };
                Some(row_offset * area.width() + col_offset)
            }
        }
    }

    /// Resolve a single cell, following formula values and detecting cycles.
    ///
    /// A referenced formula is evaluated with the referenced cell's sheet and
    /// position as context; the caller's context is restored afterwards on
    /// both success and error. Cycle keys are sheet-qualified. A formula
    /// whose result is blank reads as 0, as a formula cell never holds a
    /// blank.
    ///
    /// Only the evaluation of the referenced formula stays in this frame,
    /// which a chain of formula cells repeats per link; the lookup, the
    /// context switch, and the parse run out of line in
    /// [`enter_cell`](Self::enter_cell).
    #[inline(always)]
    fn resolve_cell(&mut self, sheet: &str, col: u32, row: u32, weight: u64) -> Result<CellValue> {
        let parsed = match self.enter_cell(sheet, col, row, weight)? {
            CellEntry::Value(value) => return Ok(value),
            CellEntry::Formula(parsed) => parsed,
        };
        let result = self.eval_expr(&parsed).map(blank_as_zero);
        drop(parsed);
        self.leave_cell();
        result
    }

    /// Reads the cell for [`resolve_cell`](Self::resolve_cell). A formula is
    /// returned parsed, with the cell's sheet and position as the context,
    /// the cell on the cycle stack, and `weight`, the native recursion of
    /// the caller's frame, charged;
    /// [`leave_cell`](Self::leave_cell) undoes that once it is evaluated. A
    /// failing parse is undone here.
    #[inline(never)]
    fn enter_cell(&mut self, sheet: &str, col: u32, row: u32, weight: u64) -> Result<CellEntry> {
        // The stack is empty unless a referenced formula is being evaluated,
        // so plain range reads build no key.
        if !self.eval_stack.is_empty() && self.eval_stack.contains(&(sheet.to_string(), col, row)) {
            let col_name = column_number_to_name(col)?;
            return Err(Error::CircularReference {
                cell: format!("{col_name}{row}"),
            });
        }
        let expr = match self.provider.get_cell(sheet, col, row) {
            CellValue::Formula { expr, .. } => expr,
            other => return Ok(CellEntry::Value(other)),
        };
        self.enter_native(weight)?;
        self.eval_stack.insert((sheet.to_string(), col, row));
        let context = CellContext {
            weight,
            sheet: sheet.to_string(),
            col,
            row,
            sheet_override: self.sheet_override.replace(sheet.to_string()),
            position: std::mem::replace(&mut self.position, (col, row)),
            in_cell: std::mem::replace(&mut self.in_cell, true),
        };
        self.cell_contexts.push(context);
        match crate::formula::parser::parse_formula_with_budget(&expr, &self.budget) {
            Ok(parsed) => Ok(CellEntry::Formula(ReleaseOnDrop(parsed))),
            Err(error) => {
                self.leave_cell();
                Err(error)
            }
        }
    }

    /// Restores what [`enter_cell`](Self::enter_cell) replaced for the
    /// innermost referenced formula.
    #[inline(never)]
    fn leave_cell(&mut self) {
        if let Some(context) = self.cell_contexts.pop() {
            self.sheet_override = context.sheet_override;
            self.position = context.position;
            self.in_cell = context.in_cell;
            self.eval_stack
                .remove(&(context.sheet, context.col, context.row));
            self.leave_native(context.weight);
        }
    }

    /// The result of `lhs op rhs` for already evaluated operands. Kept out
    /// of line so that its locals stay out of the frame of the operator walk.
    #[inline(never)]
    fn apply_binary(
        &self,
        op: BinaryOperator,
        lhs: CellValue,
        rhs: CellValue,
    ) -> Result<CellValue> {
        // Propagate errors.
        if let CellValue::Error(ref e) = lhs {
            return Ok(CellValue::Error(e.clone()));
        }
        if let CellValue::Error(ref e) = rhs {
            return Ok(CellValue::Error(e.clone()));
        }

        match op {
            BinaryOperator::Concat => {
                let ls = coerce_to_string(&lhs);
                let rs = coerce_to_string(&rhs);
                self.budget.check_output_bytes(
                    u64::try_from(ls.len().saturating_add(rs.len())).unwrap_or(u64::MAX),
                )?;
                Ok(CellValue::String(format!("{ls}{rs}")))
            }
            BinaryOperator::Add
            | BinaryOperator::Sub
            | BinaryOperator::Mul
            | BinaryOperator::Div
            | BinaryOperator::Pow => {
                let ln = coerce_to_number(&lhs)?;
                let rn = coerce_to_number(&rhs)?;
                let result = match op {
                    BinaryOperator::Add => ln + rn,
                    BinaryOperator::Sub => ln - rn,
                    BinaryOperator::Mul => ln * rn,
                    BinaryOperator::Div => {
                        if rn == 0.0 {
                            return Ok(CellValue::Error("#DIV/0!".to_string()));
                        }
                        ln / rn
                    }
                    BinaryOperator::Pow => ln.powf(rn),
                    _ => unreachable!(),
                };
                if !result.is_finite() {
                    return Ok(CellValue::Error("#NUM!".to_string()));
                }
                Ok(CellValue::Number(result))
            }
            BinaryOperator::Eq
            | BinaryOperator::Ne
            | BinaryOperator::Lt
            | BinaryOperator::Le
            | BinaryOperator::Gt
            | BinaryOperator::Ge => {
                let ord = compare_values(&lhs, &rhs);
                let result = match op {
                    BinaryOperator::Eq => ord == std::cmp::Ordering::Equal,
                    BinaryOperator::Ne => ord != std::cmp::Ordering::Equal,
                    BinaryOperator::Lt => ord == std::cmp::Ordering::Less,
                    BinaryOperator::Le => {
                        ord == std::cmp::Ordering::Less || ord == std::cmp::Ordering::Equal
                    }
                    BinaryOperator::Gt => ord == std::cmp::Ordering::Greater,
                    BinaryOperator::Ge => {
                        ord == std::cmp::Ordering::Greater || ord == std::cmp::Ordering::Equal
                    }
                    _ => unreachable!(),
                };
                Ok(CellValue::Bool(result))
            }
        }
    }

    /// Inlined into [`eval_expr`](Self::eval_expr) through its only caller,
    /// so that a nested function call costs one evaluator frame.
    #[inline(always)]
    fn eval_function(&mut self, name: &str, args: &[Expr]) -> Result<CellValue> {
        let (func, ranges) =
            functions::lookup_function_with_ranges(name).ok_or_else(|| Error::UnknownFunction {
                name: name.to_string(),
            })?;
        #[cfg(test)]
        let func = match range_read_mode() {
            RangeReadMode::Reference => {
                functions::dense_reference::lookup(&name.to_ascii_uppercase()).unwrap_or(func)
            }
            _ => func,
        };
        self.enter_native(FUNCTION_FRAME_WEIGHT)?;
        let saved = std::mem::replace(&mut self.direct_ranges, (self.depth + 1, ranges));
        let saved_rejected = std::mem::replace(&mut self.rejected_range, false);
        let result = func(args, self);
        let rejected = std::mem::replace(&mut self.rejected_range, saved_rejected);
        self.direct_ranges = saved;
        self.leave_native(FUNCTION_FRAME_WEIGHT);
        match result {
            Ok(_) | Err(Error::FormulaError(_)) if rejected => {
                Ok(CellValue::Error("#VALUE!".to_string()))
            }
            result => result,
        }
    }
}

/// The inner expression, operand, or left operand of a parenthesized,
/// unary, or binary `expr`, which the operator walk of
/// [`Evaluator::eval_operators`] descends into, or `None` for any other node.
#[inline]
fn first_operand(expr: &Expr) -> Option<&Expr> {
    match expr {
        Expr::Paren(inner) => Some(inner),
        Expr::BinaryOp { left, .. } => Some(left),
        Expr::UnaryOp { operand, .. } => Some(operand),
        _ => None,
    }
}

/// The result of the unary `op` applied to the evaluated `value`.
fn apply_unary(op: UnaryOperator, value: CellValue) -> Result<CellValue> {
    if let CellValue::Error(ref e) = value {
        return Ok(CellValue::Error(e.clone()));
    }
    let n = coerce_to_number(&value)?;
    match op {
        UnaryOperator::Neg => Ok(CellValue::Number(-n)),
        UnaryOperator::Pos => Ok(CellValue::Number(n)),
        UnaryOperator::Percent => Ok(CellValue::Number(n / 100.0)),
    }
}

/// The value a formula gives in a cell: a blank result reads as 0.
pub(crate) fn blank_as_zero(value: CellValue) -> CellValue {
    match value {
        CellValue::Empty => CellValue::Number(0.0),
        other => other,
    }
}

/// The rectangle of a range reference, or `None` when a column name is
/// invalid (reading the range then reports the error).
pub(crate) fn range_area(start: &CellReference, end: &CellReference) -> Option<CellArea> {
    let start_col = column_name_to_number(&start.col).ok()?;
    let end_col = column_name_to_number(&end.col).ok()?;
    Some(CellArea {
        min_col: start_col.min(end_col),
        min_row: start.row.min(end.row),
        max_col: start_col.max(end_col),
        max_row: start.row.max(end.row),
    })
}

// -- Type coercion helpers (pub for use by function implementations) --

/// Select the numeric value of a cell reached through a reference.
///
/// Aggregates over references use only numeric cells: numbers and dates yield
/// `Some`, and a cached formula result is inspected recursively. Empty,
/// boolean, text, and error cells yield `None`; callers decide whether an
/// error cell propagates.
pub fn reference_number(value: &CellValue) -> Option<f64> {
    match value {
        CellValue::Number(n) | CellValue::Date(n) => Some(*n),
        CellValue::Formula {
            result: Some(inner),
            ..
        } => reference_number(inner),
        _ => None,
    }
}

/// Coerce a CellValue to f64. Booleans become 0/1, empty becomes 0,
/// numeric strings are parsed. Non-numeric strings yield an error.
pub fn coerce_to_number(value: &CellValue) -> Result<f64> {
    match value {
        CellValue::Number(n) => Ok(*n),
        CellValue::Date(n) => Ok(*n),
        CellValue::Bool(b) => Ok(if *b { 1.0 } else { 0.0 }),
        CellValue::Empty => Ok(0.0),
        CellValue::String(s) => s
            .parse::<f64>()
            .map_err(|_| Error::FormulaError(format!("cannot convert \"{}\" to number", Echo(s)))),
        CellValue::Error(e) => Err(Error::FormulaError(e.clone())),
        CellValue::Formula { result, .. } => {
            if let Some(ref inner) = result {
                coerce_to_number(inner)
            } else {
                Ok(0.0)
            }
        }
        CellValue::RichString(runs) => {
            let plain = crate::rich_text::rich_text_to_plain(runs);
            plain.parse::<f64>().map_err(|_| {
                Error::FormulaError(format!("cannot convert \"{}\" to number", Echo(&plain)))
            })
        }
    }
}

/// Coerce a CellValue to a string.
pub fn coerce_to_string(value: &CellValue) -> String {
    match value {
        CellValue::String(s) => s.clone(),
        CellValue::Number(n) => {
            if n.fract() == 0.0 && n.is_finite() {
                format!("{}", *n as i64)
            } else {
                format!("{n}")
            }
        }
        CellValue::Bool(b) => {
            if *b {
                "TRUE".to_string()
            } else {
                "FALSE".to_string()
            }
        }
        CellValue::Empty => String::new(),
        CellValue::Error(e) => e.clone(),
        CellValue::Date(n) => format!("{n}"),
        CellValue::Formula { result, .. } => {
            if let Some(ref inner) = result {
                coerce_to_string(inner)
            } else {
                String::new()
            }
        }
        CellValue::RichString(runs) => crate::rich_text::rich_text_to_plain(runs),
    }
}

/// Coerce a CellValue to a boolean. Numbers: 0 is false, nonzero is true.
/// Strings "TRUE"/"FALSE" are recognized. Empty is false.
pub fn coerce_to_bool(value: &CellValue) -> Result<bool> {
    match value {
        CellValue::Bool(b) => Ok(*b),
        CellValue::Number(n) => Ok(*n != 0.0),
        CellValue::Date(n) => Ok(*n != 0.0),
        CellValue::Empty => Ok(false),
        CellValue::String(s) => match s.to_ascii_uppercase().as_str() {
            "TRUE" => Ok(true),
            "FALSE" => Ok(false),
            _ => Err(Error::FormulaError(format!(
                "cannot convert \"{}\" to boolean",
                Echo(s)
            ))),
        },
        CellValue::Error(e) => Err(Error::FormulaError(e.clone())),
        CellValue::Formula { result, .. } => {
            if let Some(ref inner) = result {
                coerce_to_bool(inner)
            } else {
                Ok(false)
            }
        }
        CellValue::RichString(runs) => {
            let plain = crate::rich_text::rich_text_to_plain(runs);
            match plain.to_ascii_uppercase().as_str() {
                "TRUE" => Ok(true),
                "FALSE" => Ok(false),
                _ => Err(Error::FormulaError(format!(
                    "cannot convert \"{}\" to boolean",
                    Echo(&plain)
                ))),
            }
        }
    }
}

/// Compare two CellValues for ordering. Uses Excel comparison semantics:
/// numbers compare numerically, strings compare case-insensitively,
/// mixed types rank as: empty < number < string < bool. Empty compares as
/// 0 with a number, as "" with text, and as FALSE with a boolean.
pub fn compare_values(lhs: &CellValue, rhs: &CellValue) -> std::cmp::Ordering {
    use std::cmp::Ordering;

    fn is_empty_text(value: &CellValue) -> bool {
        match value {
            CellValue::String(text) => text.is_empty(),
            CellValue::RichString(runs) => runs.iter().all(|run| run.text.is_empty()),
            _ => false,
        }
    }
    match (lhs, rhs) {
        (CellValue::Empty, CellValue::Number(n) | CellValue::Date(n)) => {
            return 0.0_f64.partial_cmp(n).unwrap_or(Ordering::Equal);
        }
        (CellValue::Number(n) | CellValue::Date(n), CellValue::Empty) => {
            return n.partial_cmp(&0.0).unwrap_or(Ordering::Equal);
        }
        (CellValue::Empty, CellValue::String(_) | CellValue::RichString(_)) => {
            return if is_empty_text(rhs) {
                Ordering::Equal
            } else {
                Ordering::Less
            };
        }
        (CellValue::String(_) | CellValue::RichString(_), CellValue::Empty) => {
            return if is_empty_text(lhs) {
                Ordering::Equal
            } else {
                Ordering::Greater
            };
        }
        (CellValue::Empty, CellValue::Bool(b)) => return false.cmp(b),
        (CellValue::Bool(b), CellValue::Empty) => return b.cmp(&false),
        _ => {}
    }

    fn type_rank(v: &CellValue) -> u8 {
        match v {
            CellValue::Empty => 0,
            CellValue::Number(_) | CellValue::Date(_) => 1,
            CellValue::String(_) | CellValue::RichString(_) => 2,
            CellValue::Bool(_) => 3,
            CellValue::Error(_) => 4,
            CellValue::Formula { .. } => 5,
        }
    }

    let lr = type_rank(lhs);
    let rr = type_rank(rhs);
    if lr != rr {
        return lr.cmp(&rr);
    }

    match (lhs, rhs) {
        (CellValue::Empty, CellValue::Empty) => Ordering::Equal,
        (CellValue::Number(a), CellValue::Number(b))
        | (CellValue::Date(a), CellValue::Date(b))
        | (CellValue::Number(a), CellValue::Date(b))
        | (CellValue::Date(a), CellValue::Number(b)) => a.partial_cmp(b).unwrap_or(Ordering::Equal),
        (CellValue::String(a), CellValue::String(b)) => compare_ignoring_ascii_case(a, b),
        (CellValue::Bool(a), CellValue::Bool(b)) => a.cmp(b),
        _ => Ordering::Equal,
    }
}

/// Orders `a` and `b` like their `to_ascii_lowercase` copies, without
/// allocating them for every cell of a lookup range. Equal 8-byte words are
/// skipped whole; only a word that differs, and the tail, are compared byte
/// by byte.
fn compare_ignoring_ascii_case(a: &str, b: &str) -> std::cmp::Ordering {
    fn first_difference(left: &[u8], right: &[u8]) -> Option<std::cmp::Ordering> {
        left.iter()
            .zip(right)
            .map(|(x, y)| x.to_ascii_lowercase().cmp(&y.to_ascii_lowercase()))
            .find(|ordering| ordering.is_ne())
    }

    let (a, b) = (a.as_bytes(), b.as_bytes());
    let common = a.len().min(b.len());
    let (a_words, a_tail) = a[..common].as_chunks::<8>();
    let (b_words, b_tail) = b[..common].as_chunks::<8>();
    for (left, right) in a_words.iter().zip(b_words) {
        if left != right {
            if let Some(ordering) = first_difference(left, right) {
                return ordering;
            }
        }
    }
    first_difference(a_tail, b_tail).unwrap_or_else(|| a.len().cmp(&b.len()))
}

/// A cell coordinate used as a node in the dependency graph.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct CellCoord {
    pub sheet: String,
    pub col: u32,
    pub row: u32,
}

/// Bytes of one expanded range slot, charged to the per-formula read window.
pub(crate) const CELL_VALUE_SLOT_BYTES: u64 = std::mem::size_of::<CellValue>() as u64;

fn ordering_allocation_error() -> Error {
    Error::Internal("formula ordering allocation failed".to_string())
}

/// Formula cells of one sheet sorted by `(col, row)`, each with its index in
/// the caller's formula list.
struct SheetFormulaIndex {
    cells: Vec<(u32, u32, u32)>,
    /// `(col, start, end)` slice of `cells` for each column holding formulas.
    columns: Vec<(u32, usize, usize)>,
}

impl SheetFormulaIndex {
    fn find(&self, col: u32, row: u32) -> Option<u32> {
        self.cells
            .binary_search_by(|&(c, r, _)| (c, r).cmp(&(col, row)))
            .ok()
            .map(|pos| self.cells[pos].2)
    }
}

/// Call `visit` with the index of every formula cell that `expr` references.
///
/// When `budget` is set, dependency work is charged before it is done: one
/// unit per single-cell reference and per range, plus one per formula column
/// a range covers and one per formula cell inside it. Ranges over cells
/// without formulas therefore cost the same as a single reference.
fn visit_formula_dependencies(
    expr: &Expr,
    current_sheet: &str,
    index: &HashMap<&str, SheetFormulaIndex>,
    budget: Option<&FormulaBudget>,
    mut visit: impl FnMut(u32),
) -> Result<()> {
    let mut stack = vec![expr];
    while let Some(expr) = stack.pop() {
        match expr {
            Expr::CellRef(cell_ref) => {
                let Ok(col) = column_name_to_number(&cell_ref.col) else {
                    continue;
                };
                if let Some(budget) = budget {
                    budget.charge_dependency_edges(1)?;
                }
                let sheet = cell_ref.sheet.as_deref().unwrap_or(current_sheet);
                if let Some(found) = index
                    .get(sheet)
                    .and_then(|sheet_index| sheet_index.find(col, cell_ref.row))
                {
                    visit(found);
                }
            }
            Expr::Range { start, end } => {
                let (Ok(start_col), Ok(end_col)) = (
                    column_name_to_number(&start.col),
                    column_name_to_number(&end.col),
                ) else {
                    continue;
                };
                if let Some(budget) = budget {
                    budget.charge_dependency_edges(1)?;
                }
                let sheet = start.sheet.as_deref().unwrap_or(current_sheet);
                let Some(sheet_index) = index.get(sheet) else {
                    continue;
                };
                let (min_col, max_col) = (start_col.min(end_col), start_col.max(end_col));
                let (min_row, max_row) = (start.row.min(end.row), start.row.max(end.row));
                let first = sheet_index
                    .columns
                    .partition_point(|&(col, _, _)| col < min_col);
                for &(col, from, to) in &sheet_index.columns[first..] {
                    if col > max_col {
                        break;
                    }
                    let cells = &sheet_index.cells[from..to];
                    let low = cells.partition_point(|&(_, row, _)| row < min_row);
                    let high = cells.partition_point(|&(_, row, _)| row <= max_row);
                    if let Some(budget) = budget {
                        let found = u64::try_from(high - low).unwrap_or(u64::MAX);
                        budget.charge_dependency_edges(found.saturating_add(1))?;
                    }
                    for &(_, _, found) in &cells[low..high] {
                        visit(found);
                    }
                }
            }
            Expr::Function { args, .. } => {
                for arg in args.iter().rev() {
                    stack.push(arg);
                }
            }
            Expr::BinaryOp { left, right, .. } => {
                stack.push(right);
                stack.push(left);
            }
            Expr::UnaryOp { operand, .. } | Expr::Paren(operand) => stack.push(operand),
            _ => {}
        }
    }
    Ok(())
}

/// Order workbook formula cells so that each one follows every formula cell
/// it references, and return indices into `formula_cells`.
///
/// Unlike [`build_dependency_graph`], only edges between formula cells are
/// stored (four bytes each), so a range over plain values adds no edges
/// whatever its size. Dependency work is charged as described on
/// [`FormulaLimits::operation_dependency_edges`](crate::formula::FormulaLimits::operation_dependency_edges)
/// and queue work as in [`topological_sort`], whose tie order
/// `(sheet name, row, column)` this function keeps. Cycles and duplicate
/// coordinates return [`Error::CircularReference`].
pub(crate) fn order_formula_cells(
    formula_cells: &[(CellCoord, Expr)],
    budget: &FormulaBudget,
) -> Result<Vec<usize>> {
    let count = formula_cells.len();
    let cycle = || Error::CircularReference {
        cell: "multiple cells".to_string(),
    };

    let mut by_sheet: HashMap<&str, Vec<(u32, u32, u32)>> = HashMap::new();
    for (idx, (coord, _)) in formula_cells.iter().enumerate() {
        let idx = u32::try_from(idx)
            .map_err(|_| Error::Internal("too many formula cells to order".to_string()))?;
        let cells = by_sheet.entry(coord.sheet.as_str()).or_default();
        cells
            .try_reserve(1)
            .map_err(|_| ordering_allocation_error())?;
        cells.push((coord.col, coord.row, idx));
    }
    let mut index: HashMap<&str, SheetFormulaIndex> = HashMap::new();
    index
        .try_reserve(by_sheet.len())
        .map_err(|_| ordering_allocation_error())?;
    for (sheet, mut cells) in by_sheet {
        cells.sort_unstable();
        if cells
            .windows(2)
            .any(|pair| (pair[0].0, pair[0].1) == (pair[1].0, pair[1].1))
        {
            return Err(cycle());
        }
        let mut columns = Vec::new();
        let mut start = 0;
        while start < cells.len() {
            let col = cells[start].0;
            let end = start + cells[start..].partition_point(|&(c, _, _)| c == col);
            columns
                .try_reserve(1)
                .map_err(|_| ordering_allocation_error())?;
            columns.push((col, start, end));
            start = end;
        }
        index.insert(sheet, SheetFormulaIndex { cells, columns });
    }

    // First pass: charge the work and count edges in both directions.
    let mut in_degree: Vec<usize> = Vec::new();
    in_degree
        .try_reserve_exact(count)
        .map_err(|_| ordering_allocation_error())?;
    in_degree.resize(count, 0);
    let mut offsets: Vec<usize> = Vec::new();
    offsets
        .try_reserve_exact(count + 1)
        .map_err(|_| ordering_allocation_error())?;
    offsets.resize(count + 1, 0);
    for (idx, (coord, expr)) in formula_cells.iter().enumerate() {
        let mut found = 0usize;
        visit_formula_dependencies(expr, &coord.sheet, &index, Some(budget), |dependency| {
            offsets[dependency as usize + 1] += 1;
            found += 1;
        })?;
        in_degree[idx] = found;
    }
    for idx in 0..count {
        offsets[idx + 1] += offsets[idx];
    }

    // Second pass: store each formula's dependents contiguously.
    let edge_count = offsets[count];
    let mut dependents: Vec<u32> = Vec::new();
    dependents
        .try_reserve_exact(edge_count)
        .map_err(|_| ordering_allocation_error())?;
    dependents.resize(edge_count, 0);
    let mut cursor = offsets.clone();
    for (idx, (coord, expr)) in formula_cells.iter().enumerate() {
        let dependent = idx as u32;
        visit_formula_dependencies(expr, &coord.sheet, &index, None, |dependency| {
            let slot = &mut cursor[dependency as usize];
            dependents[*slot] = dependent;
            *slot += 1;
        })?;
    }
    drop(cursor);
    drop(index);

    // Rank formulas by (sheet name, row, column) for deterministic ties.
    let mut by_rank: Vec<u32> = Vec::new();
    by_rank
        .try_reserve_exact(count)
        .map_err(|_| ordering_allocation_error())?;
    by_rank.extend(0..count as u32);
    by_rank.sort_unstable_by(|&a, &b| {
        let (a, b) = (&formula_cells[a as usize].0, &formula_cells[b as usize].0);
        (a.sheet.as_str(), a.row, a.col).cmp(&(b.sheet.as_str(), b.row, b.col))
    });
    let mut rank: Vec<u32> = Vec::new();
    rank.try_reserve_exact(count)
        .map_err(|_| ordering_allocation_error())?;
    rank.resize(count, 0);
    for (position, &idx) in by_rank.iter().enumerate() {
        rank[idx as usize] = position as u32;
    }

    // Kahn's algorithm, charged like `topological_sort_with_budget`.
    let mut queue: BinaryHeap<Reverse<u32>> = BinaryHeap::new();
    queue
        .try_reserve(count)
        .map_err(|_| ordering_allocation_error())?;
    for idx in 0..count {
        if in_degree[idx] == 0 {
            budget.charge_ready_queue_ops(1)?;
            queue.push(Reverse(rank[idx]));
        }
    }
    let mut sorted = Vec::new();
    sorted
        .try_reserve_exact(count)
        .map_err(|_| ordering_allocation_error())?;
    while let Some(Reverse(position)) = queue.pop() {
        budget.charge_ready_queue_ops(1)?;
        let idx = by_rank[position as usize] as usize;
        sorted.push(idx);
        for &dependent in &dependents[offsets[idx]..offsets[idx + 1]] {
            let degree = &mut in_degree[dependent as usize];
            *degree -= 1;
            if *degree == 0 {
                budget.charge_ready_queue_ops(1)?;
                queue.push(Reverse(rank[dependent as usize]));
            }
        }
    }
    if sorted.len() != count {
        return Err(cycle());
    }
    Ok(sorted)
}

/// Build a dependency graph from formula cells.
/// Returns a map from each formula cell to the cells it depends on.
pub fn build_dependency_graph(
    formula_cells: &[(CellCoord, String)],
) -> Result<HashMap<CellCoord, Vec<CellCoord>>> {
    let budget = FormulaBudget::secure_calculation();
    let mut parsed_cells = ReleaseOnDrop(Vec::new());
    for (coord, formula_str) in formula_cells {
        let expr = crate::formula::parser::parse_formula_with_budget(formula_str, &budget)?;
        parsed_cells.push((coord.clone(), expr));
    }
    build_dependency_graph_from_parsed_with_budget(&parsed_cells, &budget)
}

/// Build a dependency graph from formula cells that have already been parsed.
/// Returns a map from each formula cell to the cells it depends on.
pub fn build_dependency_graph_from_parsed(
    formula_cells: &[(CellCoord, Expr)],
) -> Result<HashMap<CellCoord, Vec<CellCoord>>> {
    let budget = FormulaBudget::secure_calculation();
    build_dependency_graph_from_parsed_with_budget(formula_cells, &budget)
}

/// Build a dependency graph while charging an existing calculation budget.
pub(crate) fn build_dependency_graph_from_parsed_with_budget(
    formula_cells: &[(CellCoord, Expr)],
    budget: &FormulaBudget,
) -> Result<HashMap<CellCoord, Vec<CellCoord>>> {
    let mut deps: HashMap<CellCoord, Vec<CellCoord>> = HashMap::new();
    deps.try_reserve(formula_cells.len())
        .map_err(|_| Error::Internal("formula graph allocation failed".to_string()))?;
    for (coord, expr) in formula_cells {
        let refs = extract_cell_refs(expr, &coord.sheet, budget)?;
        deps.insert(coord.clone(), refs);
    }
    Ok(deps)
}

/// Extract all cell references from a parsed expression.
fn extract_cell_refs(
    expr: &Expr,
    current_sheet: &str,
    budget: &FormulaBudget,
) -> Result<Vec<CellCoord>> {
    let mut refs = Vec::new();
    let mut stack = vec![expr];
    while let Some(expr) = stack.pop() {
        match expr {
            Expr::CellRef(cell_ref) => {
                let sheet = cell_ref
                    .sheet
                    .as_deref()
                    .unwrap_or(current_sheet)
                    .to_string();
                if let Ok(col) = column_name_to_number(&cell_ref.col) {
                    budget.charge_dependency_edges(1)?;
                    refs.try_reserve(1).map_err(|_| {
                        Error::Internal("formula graph allocation failed".to_string())
                    })?;
                    refs.push(CellCoord {
                        sheet,
                        col,
                        row: cell_ref.row,
                    });
                }
            }
            Expr::Range { start, end } => {
                let sheet = start.sheet.as_deref().unwrap_or(current_sheet).to_string();
                if let (Ok(start_col), Ok(end_col)) = (
                    column_name_to_number(&start.col),
                    column_name_to_number(&end.col),
                ) {
                    let min_col = start_col.min(end_col);
                    let max_col = start_col.max(end_col);
                    let min_row = start.row.min(end.row);
                    let max_row = start.row.max(end.row);
                    let width = u64::from(max_col - min_col).checked_add(1).ok_or_else(|| {
                        Error::Internal("formula range width overflow".to_string())
                    })?;
                    let height = u64::from(max_row - min_row).checked_add(1).ok_or_else(|| {
                        Error::Internal("formula range height overflow".to_string())
                    })?;
                    let area = width.saturating_mul(height);
                    budget.charge_dependency_edges(area)?;
                    let capacity = usize::try_from(area).map_err(|_| {
                        Error::Internal("formula graph capacity overflow".to_string())
                    })?;
                    refs.try_reserve(capacity).map_err(|_| {
                        Error::Internal("formula graph allocation failed".to_string())
                    })?;
                    for r in min_row..=max_row {
                        for c in min_col..=max_col {
                            refs.push(CellCoord {
                                sheet: sheet.clone(),
                                col: c,
                                row: r,
                            });
                        }
                    }
                }
            }
            Expr::Function { args, .. } => {
                for arg in args.iter().rev() {
                    stack.push(arg);
                }
            }
            Expr::BinaryOp { left, right, .. } => {
                stack.push(right);
                stack.push(left);
            }
            Expr::UnaryOp { operand, .. } | Expr::Paren(operand) => stack.push(operand),
            _ => {}
        }
    }
    Ok(refs)
}

/// Topological sort of formula cells based on dependencies.
/// Returns cells in evaluation order (dependencies first).
/// Detects cycles and returns an error if found.
pub fn topological_sort(
    formula_cells: &[CellCoord],
    deps: &HashMap<CellCoord, Vec<CellCoord>>,
) -> Result<Vec<CellCoord>> {
    let budget = FormulaBudget::secure_calculation();
    topological_sort_with_budget(formula_cells, deps, &budget)
}

/// Deterministically sort formula cells while charging queue operations.
pub(crate) fn topological_sort_with_budget(
    formula_cells: &[CellCoord],
    deps: &HashMap<CellCoord, Vec<CellCoord>>,
    budget: &FormulaBudget,
) -> Result<Vec<CellCoord>> {
    let mut formula_set: HashSet<CellCoord> = HashSet::new();
    formula_set
        .try_reserve(formula_cells.len())
        .map_err(|_| Error::Internal("formula ordering allocation failed".to_string()))?;
    formula_set.extend(formula_cells.iter().cloned());

    let mut in_degree: HashMap<CellCoord, usize> = HashMap::new();
    let mut dependents: HashMap<CellCoord, Vec<CellCoord>> = HashMap::new();
    in_degree
        .try_reserve(formula_cells.len())
        .map_err(|_| Error::Internal("formula ordering allocation failed".to_string()))?;
    dependents
        .try_reserve(formula_cells.len())
        .map_err(|_| Error::Internal("formula ordering allocation failed".to_string()))?;

    for cell in formula_cells {
        in_degree.entry(cell.clone()).or_insert(0);
    }

    for (cell, cell_deps) in deps {
        let dep_count = cell_deps.iter().filter(|d| formula_set.contains(d)).count();
        in_degree.insert(cell.clone(), dep_count);
        for dep in cell_deps {
            if formula_set.contains(dep) {
                let entries = dependents.entry(dep.clone()).or_default();
                entries.try_reserve(1).map_err(|_| {
                    Error::Internal("formula ordering allocation failed".to_string())
                })?;
                entries.push(cell.clone());
            }
        }
    }

    // Kahn's algorithm
    let mut queue: BinaryHeap<Reverse<(String, u32, u32)>> = BinaryHeap::new();
    queue
        .try_reserve(formula_cells.len())
        .map_err(|_| Error::Internal("formula ordering allocation failed".to_string()))?;
    for (cell, degree) in &in_degree {
        if *degree == 0 {
            budget.charge_ready_queue_ops(1)?;
            queue.push(Reverse((cell.sheet.clone(), cell.row, cell.col)));
        }
    }

    let mut sorted = Vec::new();
    sorted
        .try_reserve_exact(formula_cells.len())
        .map_err(|_| Error::Internal("formula ordering allocation failed".to_string()))?;
    let mut visited = 0;

    while let Some(Reverse((sheet, row, col))) = queue.pop() {
        budget.charge_ready_queue_ops(1)?;
        let cell = CellCoord { sheet, col, row };
        sorted.push(cell.clone());
        visited += 1;
        if let Some(cell_dependents) = dependents.get(&cell) {
            for dep in cell_dependents {
                if let Some(deg) = in_degree.get_mut(dep) {
                    *deg -= 1;
                    if *deg == 0 {
                        budget.charge_ready_queue_ops(1)?;
                        queue.push(Reverse((dep.sheet.clone(), dep.row, dep.col)));
                    }
                }
            }
        }
    }

    if visited != formula_cells.len() {
        return Err(Error::CircularReference {
            cell: "multiple cells".to_string(),
        });
    }

    Ok(sorted)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::formula::ast::{BinaryOperator, CellReference, Expr, UnaryOperator};
    use crate::formula::budget::{FormulaBudget, FormulaLimits};
    use crate::formula::parser::parse_formula;

    fn make_snapshot() -> CellSnapshot {
        CellSnapshot::new("Sheet1".to_string())
    }

    struct CountingProvider(std::cell::Cell<u64>);

    impl CellDataProvider for CountingProvider {
        fn get_cell(&self, _sheet: &str, _col: u32, _row: u32) -> CellValue {
            self.0.set(self.0.get() + 1);
            CellValue::Empty
        }

        fn current_sheet(&self) -> &str {
            "Sheet1"
        }
    }

    #[test]
    fn string_comparison_matches_ascii_lowercased_copies() {
        let words = [
            "",
            "a",
            "A",
            "ab",
            "aB",
            "b",
            "Z",
            "_",
            "[",
            "abc",
            "ABD",
            "Caf\u{e9}",
            "CAF\u{c9}",
            "caf\u{c9}",
            "\u{212a}",
            "k",
            "\u{d55c}",
            "a\u{0}",
        ];
        for left in words {
            for right in words {
                assert_eq!(
                    compare_values(
                        &CellValue::String(left.to_string()),
                        &CellValue::String(right.to_string())
                    ),
                    left.to_ascii_lowercase().cmp(&right.to_ascii_lowercase()),
                    "{left:?} vs {right:?}"
                );
            }
        }
    }

    #[test]
    fn long_string_comparison_matches_ascii_lowercased_copies() {
        const CHARS: [char; 10] = ['a', 'A', 'b', 'B', 'Z', '_', '[', '0', '\u{e9}', '\u{212a}'];
        let mut state = 0x9e37_79b9_7f4a_7c15_u64;
        let mut next = move |bound: u64| {
            state ^= state << 13;
            state ^= state >> 7;
            state ^= state << 17;
            state % bound
        };
        for _ in 0..20_000 {
            let left: String = (0..next(70))
                .map(|_| CHARS[next(CHARS.len() as u64) as usize])
                .collect();
            // Derive the right side so that long shared prefixes, case-only
            // differences and length differences around block edges occur.
            let mut right: Vec<char> = left
                .chars()
                .map(|c| match next(4) {
                    0 => c.to_ascii_uppercase(),
                    1 => c.to_ascii_lowercase(),
                    _ => c,
                })
                .collect();
            match next(4) {
                0 if !right.is_empty() => {
                    let at = next(right.len() as u64) as usize;
                    right[at] = CHARS[next(CHARS.len() as u64) as usize];
                }
                1 => right.truncate(next(right.len() as u64 + 1) as usize),
                2 => right.push(CHARS[next(CHARS.len() as u64) as usize]),
                _ => {}
            }
            let right: String = right.into_iter().collect();
            for (a, b) in [(&left, &right), (&right, &left)] {
                assert_eq!(
                    compare_values(&CellValue::String(a.clone()), &CellValue::String(b.clone())),
                    a.to_ascii_lowercase().cmp(&b.to_ascii_lowercase()),
                    "{a:?} vs {b:?}"
                );
            }
        }
    }

    #[test]
    fn range_budget_is_checked_before_provider_calls() {
        let provider = CountingProvider(std::cell::Cell::new(0));
        let limits = FormulaLimits {
            operation_range_cells: 4,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let mut evaluator = Evaluator::with_budget(&provider, budget);
        let start = CellReference {
            col: "A".to_string(),
            row: 1,
            abs_col: false,
            abs_row: false,
            sheet: None,
        };
        let end = CellReference {
            col: "B".to_string(),
            row: 2,
            abs_col: false,
            abs_row: false,
            sheet: None,
        };

        assert_eq!(evaluator.expand_range(&start, &end).unwrap().len(), 4);
        assert_eq!(provider.0.get(), 4);
        let error = evaluator.expand_range(&start, &start).unwrap_err();
        assert_eq!(
            error.resource_metadata().unwrap().dimension_code(),
            "range_cell_count"
        );
        assert_eq!(provider.0.get(), 4);
    }

    #[test]
    fn ready_queue_budget_is_cumulative_and_deterministic() {
        let a = CellCoord {
            sheet: "Sheet1".to_string(),
            col: 1,
            row: 1,
        };
        let b = CellCoord {
            sheet: "Sheet1".to_string(),
            col: 2,
            row: 1,
        };
        let deps = HashMap::from([(a.clone(), vec![]), (b.clone(), vec![])]);
        let limits = FormulaLimits {
            operation_ready_queue_ops: 4,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        assert_eq!(
            topological_sort_with_budget(&[b.clone(), a.clone()], &deps, &budget).unwrap(),
            vec![a.clone(), b.clone()]
        );

        let limits = FormulaLimits {
            operation_ready_queue_ops: 3,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let error = topological_sort_with_budget(&[a, b], &deps, &budget).unwrap_err();
        assert_eq!(
            error.resource_metadata().unwrap().dimension_code(),
            "operation_count"
        );
    }

    #[test]
    fn large_independent_graph_has_exact_bounded_queue_work() {
        let cells: Vec<CellCoord> = (1..=1_024)
            .rev()
            .map(|row| CellCoord {
                sheet: "Sheet1".to_string(),
                col: 1,
                row,
            })
            .collect();
        let deps: HashMap<CellCoord, Vec<CellCoord>> = cells
            .iter()
            .cloned()
            .map(|cell| (cell, Vec::new()))
            .collect();
        let limits = FormulaLimits {
            operation_ready_queue_ops: 2_048,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let sorted = topological_sort_with_budget(&cells, &deps, &budget).unwrap();
        assert_eq!((sorted[0].row, sorted[1_023].row), (1, 1_024));

        let limits = FormulaLimits {
            operation_ready_queue_ops: 2_047,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let error = topological_sort_with_budget(&cells, &deps, &budget).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!((metadata.limit(), metadata.observed()), (2_047, 2_048));
    }

    #[test]
    fn dependency_edge_boundaries_are_exact() {
        let coord = CellCoord {
            sheet: "Sheet1".to_string(),
            col: 1,
            row: 1,
        };
        let expression = parse_formula("SUM(A1,B1,C1,D1)").unwrap();
        let limits = FormulaLimits {
            operation_dependency_edges: 4,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let graph = build_dependency_graph_from_parsed_with_budget(
            &[(coord.clone(), expression.clone())],
            &budget,
        )
        .unwrap();
        assert_eq!(graph[&coord].len(), 4);

        let limits = FormulaLimits {
            operation_dependency_edges: 3,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let error = build_dependency_graph_from_parsed_with_budget(&[(coord, expression)], &budget)
            .unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!((metadata.limit(), metadata.observed()), (3, 4));
        assert_eq!(metadata.dimension_code(), "dependency_edge_count");
    }

    #[test]
    fn dependency_range_is_rejected_before_materialization() {
        let limits = FormulaLimits {
            operation_range_cells: 0,
            operation_dependency_edges: 4,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let coord = CellCoord {
            sheet: "Sheet1".to_string(),
            col: 1,
            row: 1,
        };
        let expression = parse_formula("A1:C2").unwrap();

        let error = build_dependency_graph_from_parsed_with_budget(&[(coord, expression)], &budget)
            .unwrap_err();

        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.dimension_code(), "dependency_edge_count");
        assert_eq!((metadata.limit(), metadata.observed()), (4, 6));
    }

    fn parsed_formula_cells(cells: &[(u32, u32, &str)]) -> Vec<(CellCoord, Expr)> {
        cells
            .iter()
            .map(|&(col, row, formula)| {
                (
                    CellCoord {
                        sheet: "Sheet1".to_string(),
                        col,
                        row,
                    },
                    parse_formula(formula).unwrap(),
                )
            })
            .collect()
    }

    fn edge_limits(edges: u64) -> FormulaBudget {
        FormulaBudget::for_calculation(FormulaLimits {
            operation_dependency_edges: edges,
            ..FormulaLimits::secure_default()
        })
        .unwrap()
    }

    #[test]
    fn formula_order_matches_the_full_graph_order() {
        let cells = parsed_formula_cells(&[
            (3, 1, "SUM(B1:B3)"),
            (2, 2, "A1*2"),
            (2, 3, "D9+Sheet2!A1"),
            (4, 9, "1"),
            (1, 1, "7"),
            (5, 1, "C1+B2"),
        ]);
        let order = order_formula_cells(&cells, &FormulaBudget::secure_calculation()).unwrap();
        let graph = build_dependency_graph_from_parsed(&cells).unwrap();
        let coords: Vec<CellCoord> = cells.iter().map(|(coord, _)| coord.clone()).collect();
        let expected = topological_sort(&coords, &graph).unwrap();
        let actual: Vec<CellCoord> = order.iter().map(|&idx| coords[idx].clone()).collect();
        assert_eq!(actual, expected);
    }

    #[test]
    fn running_total_ranges_over_values_cost_one_unit_each() {
        // Charging every range cell made this n * (n + 1) / 2 units.
        let formulas: Vec<String> = (1..=300).map(|row| format!("SUM(B$1:B{row})")).collect();
        let cells: Vec<(u32, u32, &str)> = formulas
            .iter()
            .zip(1..)
            .map(|(formula, row)| (3, row, formula.as_str()))
            .collect();
        let cells = parsed_formula_cells(&cells);
        assert_eq!(
            order_formula_cells(&cells, &edge_limits(300))
                .unwrap()
                .len(),
            300
        );
        let error = order_formula_cells(&cells, &edge_limits(299)).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.dimension_code(), "dependency_edge_count");
        assert_eq!((metadata.limit(), metadata.observed()), (299, 300));
    }

    #[test]
    fn ranges_over_formula_cells_charge_each_column_and_cell() {
        // One unit for the range, then 1 + 2 for column A and 1 + 1 for B.
        let cells = parsed_formula_cells(&[
            (3, 1, "SUM(A1:B10)"),
            (1, 2, "1"),
            (1, 3, "2"),
            (2, 5, "3"),
            (1, 11, "4"),
        ]);
        let order = order_formula_cells(&cells, &edge_limits(6)).unwrap();
        let position = |idx| order.iter().position(|&found| found == idx).unwrap();
        assert!([1, 2, 3]
            .iter()
            .all(|&dependency| position(dependency) < position(0)));
        let error = order_formula_cells(&cells, &edge_limits(5)).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!((metadata.limit(), metadata.observed()), (5, 6));
    }

    #[test]
    fn formula_order_rejects_cycles_and_duplicate_cells() {
        let cycle = parsed_formula_cells(&[(1, 1, "SUM(B1:B2)"), (2, 2, "A1+1")]);
        assert!(matches!(
            order_formula_cells(&cycle, &FormulaBudget::secure_calculation()),
            Err(Error::CircularReference { .. })
        ));
        let duplicate = parsed_formula_cells(&[(1, 1, "1"), (1, 1, "2")]);
        assert!(matches!(
            order_formula_cells(&duplicate, &FormulaBudget::secure_calculation()),
            Err(Error::CircularReference { .. })
        ));
    }

    #[test]
    fn range_slots_are_charged_to_the_formula_window_before_reads() {
        let provider = CountingProvider(std::cell::Cell::new(0));
        let limits = FormulaLimits {
            per_formula_read_bytes: 4 * CELL_VALUE_SLOT_BYTES,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let mut evaluator = Evaluator::with_budget(&provider, budget.clone());
        let cell = |col: &str, row| CellReference {
            col: col.to_string(),
            row,
            abs_col: false,
            abs_row: false,
            sheet: None,
        };
        assert_eq!(
            evaluator
                .expand_range(&cell("A", 1), &cell("B", 2))
                .unwrap()
                .len(),
            4
        );
        let error = evaluator
            .expand_range(&cell("A", 1), &cell("A", 1))
            .unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.dimension_code(), "retained_bytes");
        assert_eq!(provider.0.get(), 4);

        budget.begin_formula();
        assert_eq!(
            evaluator
                .expand_range(&cell("A", 1), &cell("A", 1))
                .unwrap()
                .len(),
            1
        );
    }

    // -- Literal evaluation --

    #[test]
    fn eval_number_literal() {
        let snap = make_snapshot();
        let result = evaluate(&Expr::Number(42.0), &snap).unwrap();
        assert_eq!(result, CellValue::Number(42.0));
    }

    #[test]
    fn eval_string_literal() {
        let snap = make_snapshot();
        let result = evaluate(&Expr::String("hello".to_string()), &snap).unwrap();
        assert_eq!(result, CellValue::String("hello".to_string()));
    }

    #[test]
    fn eval_bool_literal() {
        let snap = make_snapshot();
        assert_eq!(
            evaluate(&Expr::Bool(true), &snap).unwrap(),
            CellValue::Bool(true)
        );
        assert_eq!(
            evaluate(&Expr::Bool(false), &snap).unwrap(),
            CellValue::Bool(false)
        );
    }

    #[test]
    fn eval_error_literal() {
        let snap = make_snapshot();
        let result = evaluate(&Expr::Error("#N/A".to_string()), &snap).unwrap();
        assert_eq!(result, CellValue::Error("#N/A".to_string()));
    }

    #[test]
    fn eval_missing_argument_as_empty() {
        let snap = make_snapshot();
        let expr = parse_formula("IF(TRUE,,1)").unwrap();
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Empty);
    }

    // -- Binary operations --

    #[test]
    fn eval_add() {
        let snap = make_snapshot();
        let expr = Expr::BinaryOp {
            op: BinaryOperator::Add,
            left: Box::new(Expr::Number(10.0)),
            right: Box::new(Expr::Number(5.0)),
        };
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Number(15.0));
    }

    #[test]
    fn eval_sub() {
        let snap = make_snapshot();
        let expr = Expr::BinaryOp {
            op: BinaryOperator::Sub,
            left: Box::new(Expr::Number(10.0)),
            right: Box::new(Expr::Number(3.0)),
        };
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Number(7.0));
    }

    #[test]
    fn eval_mul() {
        let snap = make_snapshot();
        let expr = Expr::BinaryOp {
            op: BinaryOperator::Mul,
            left: Box::new(Expr::Number(4.0)),
            right: Box::new(Expr::Number(3.0)),
        };
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Number(12.0));
    }

    #[test]
    fn eval_div() {
        let snap = make_snapshot();
        let expr = Expr::BinaryOp {
            op: BinaryOperator::Div,
            left: Box::new(Expr::Number(10.0)),
            right: Box::new(Expr::Number(4.0)),
        };
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Number(2.5));
    }

    #[test]
    fn eval_div_by_zero() {
        let snap = make_snapshot();
        let expr = Expr::BinaryOp {
            op: BinaryOperator::Div,
            left: Box::new(Expr::Number(1.0)),
            right: Box::new(Expr::Number(0.0)),
        };
        assert_eq!(
            evaluate(&expr, &snap).unwrap(),
            CellValue::Error("#DIV/0!".to_string())
        );
    }

    #[test]
    fn eval_pow() {
        let snap = make_snapshot();
        let expr = Expr::BinaryOp {
            op: BinaryOperator::Pow,
            left: Box::new(Expr::Number(2.0)),
            right: Box::new(Expr::Number(10.0)),
        };
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Number(1024.0));
    }

    #[test]
    fn eval_negative_fractional_power_returns_num_error() {
        let snap = make_snapshot();
        let expr = parse_formula("(-8)^0.5").unwrap();

        assert_eq!(
            evaluate(&expr, &snap).unwrap(),
            CellValue::Error("#NUM!".to_string())
        );
    }

    #[test]
    fn eval_concat() {
        let snap = make_snapshot();
        let expr = Expr::BinaryOp {
            op: BinaryOperator::Concat,
            left: Box::new(Expr::String("hello".to_string())),
            right: Box::new(Expr::String(" world".to_string())),
        };
        assert_eq!(
            evaluate(&expr, &snap).unwrap(),
            CellValue::String("hello world".to_string())
        );
    }

    #[test]
    fn eval_eq() {
        let snap = make_snapshot();
        let expr = Expr::BinaryOp {
            op: BinaryOperator::Eq,
            left: Box::new(Expr::Number(5.0)),
            right: Box::new(Expr::Number(5.0)),
        };
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Bool(true));
    }

    #[test]
    fn eval_ne() {
        let snap = make_snapshot();
        let expr = Expr::BinaryOp {
            op: BinaryOperator::Ne,
            left: Box::new(Expr::Number(5.0)),
            right: Box::new(Expr::Number(3.0)),
        };
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Bool(true));
    }

    #[test]
    fn eval_lt() {
        let snap = make_snapshot();
        let expr = Expr::BinaryOp {
            op: BinaryOperator::Lt,
            left: Box::new(Expr::Number(3.0)),
            right: Box::new(Expr::Number(5.0)),
        };
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Bool(true));
    }

    #[test]
    fn eval_le() {
        let snap = make_snapshot();
        let expr = Expr::BinaryOp {
            op: BinaryOperator::Le,
            left: Box::new(Expr::Number(5.0)),
            right: Box::new(Expr::Number(5.0)),
        };
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Bool(true));
    }

    #[test]
    fn eval_gt() {
        let snap = make_snapshot();
        let expr = Expr::BinaryOp {
            op: BinaryOperator::Gt,
            left: Box::new(Expr::Number(5.0)),
            right: Box::new(Expr::Number(3.0)),
        };
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Bool(true));
    }

    #[test]
    fn eval_ge() {
        let snap = make_snapshot();
        let expr = Expr::BinaryOp {
            op: BinaryOperator::Ge,
            left: Box::new(Expr::Number(5.0)),
            right: Box::new(Expr::Number(5.0)),
        };
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Bool(true));
    }

    // -- Unary operations --

    #[test]
    fn eval_unary_neg() {
        let snap = make_snapshot();
        let expr = Expr::UnaryOp {
            op: UnaryOperator::Neg,
            operand: Box::new(Expr::Number(7.0)),
        };
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Number(-7.0));
    }

    #[test]
    fn eval_unary_pos() {
        let snap = make_snapshot();
        let expr = Expr::UnaryOp {
            op: UnaryOperator::Pos,
            operand: Box::new(Expr::Number(7.0)),
        };
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Number(7.0));
    }

    #[test]
    fn eval_unary_percent() {
        let snap = make_snapshot();
        let expr = Expr::UnaryOp {
            op: UnaryOperator::Percent,
            operand: Box::new(Expr::Number(50.0)),
        };
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Number(0.5));
    }

    // -- Cell reference resolution --

    #[test]
    fn eval_cell_ref() {
        let mut snap = make_snapshot();
        snap.set_cell("Sheet1", 1, 1, CellValue::Number(42.0));
        let expr = Expr::CellRef(CellReference {
            col: "A".to_string(),
            row: 1,
            abs_col: false,
            abs_row: false,
            sheet: None,
        });
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Number(42.0));
    }

    #[test]
    fn eval_cell_ref_empty() {
        let snap = make_snapshot();
        let expr = Expr::CellRef(CellReference {
            col: "Z".to_string(),
            row: 99,
            abs_col: false,
            abs_row: false,
            sheet: None,
        });
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Empty);
    }

    #[test]
    fn eval_cell_ref_cross_sheet() {
        let mut snap = make_snapshot();
        snap.set_cell("Sheet2", 2, 3, CellValue::String("remote".to_string()));
        let expr = Expr::CellRef(CellReference {
            col: "B".to_string(),
            row: 3,
            abs_col: false,
            abs_row: false,
            sheet: Some("Sheet2".to_string()),
        });
        assert_eq!(
            evaluate(&expr, &snap).unwrap(),
            CellValue::String("remote".to_string())
        );
    }

    // -- Range expansion --

    #[test]
    fn eval_range_expansion() {
        let mut snap = make_snapshot();
        snap.set_cell("Sheet1", 1, 1, CellValue::Number(1.0));
        snap.set_cell("Sheet1", 1, 2, CellValue::Number(2.0));
        snap.set_cell("Sheet1", 1, 3, CellValue::Number(3.0));
        let expr = parse_formula("SUM(A1:A3)").unwrap();
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Number(6.0));
    }

    #[test]
    fn eval_range_2d() {
        let mut snap = make_snapshot();
        snap.set_cell("Sheet1", 1, 1, CellValue::Number(1.0));
        snap.set_cell("Sheet1", 2, 1, CellValue::Number(2.0));
        snap.set_cell("Sheet1", 1, 2, CellValue::Number(3.0));
        snap.set_cell("Sheet1", 2, 2, CellValue::Number(4.0));
        let expr = parse_formula("SUM(A1:B2)").unwrap();
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Number(10.0));
    }

    #[test]
    fn eval_sum_range_propagates_cell_errors() {
        let mut snap = make_snapshot();
        snap.set_cell("Sheet1", 1, 1, CellValue::Number(1.0));
        snap.set_cell("Sheet1", 1, 2, CellValue::Error("#DIV/0!".to_string()));
        let expr = parse_formula("SUM(A1:A2)").unwrap();

        let error = evaluate(&expr, &snap).unwrap_err();
        assert!(error.to_string().contains("#DIV/0!"));
    }

    #[test]
    fn eval_sum_range_skips_non_numeric_text() {
        let mut snap = make_snapshot();
        snap.set_cell("Sheet1", 1, 1, CellValue::Number(1.0));
        snap.set_cell("Sheet1", 1, 2, CellValue::String("text".to_string()));
        let expr = parse_formula("SUM(A1:A2)").unwrap();

        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Number(1.0));
    }

    #[test]
    fn eval_blank_cell_compares_as_zero_against_numbers() {
        let snap = make_snapshot();

        assert_eq!(
            evaluate(&parse_formula("A1=0").unwrap(), &snap).unwrap(),
            CellValue::Bool(true)
        );
        assert_eq!(
            evaluate(&parse_formula("A1<>0").unwrap(), &snap).unwrap(),
            CellValue::Bool(false)
        );
        assert_eq!(
            evaluate(&parse_formula("A1<1").unwrap(), &snap).unwrap(),
            CellValue::Bool(true)
        );
    }

    #[test]
    fn eval_row_and_column_without_reference_use_evaluator_position() {
        let snap = make_snapshot();
        let mut evaluator = Evaluator::new(&snap);
        evaluator.set_position(3, 5);

        assert_eq!(
            evaluator
                .eval_expr(&parse_formula("ROW()").unwrap())
                .unwrap(),
            CellValue::Number(5.0)
        );
        assert_eq!(
            evaluator
                .eval_expr(&parse_formula("COLUMN()").unwrap())
                .unwrap(),
            CellValue::Number(3.0)
        );
    }

    #[test]
    fn eval_row_and_column_preserve_default_and_explicit_references() {
        let snap = make_snapshot();

        assert_eq!(
            evaluate(&parse_formula("ROW()").unwrap(), &snap).unwrap(),
            CellValue::Number(1.0)
        );
        assert_eq!(
            evaluate(&parse_formula("ROW(A7)").unwrap(), &snap).unwrap(),
            CellValue::Number(7.0)
        );
        assert_eq!(
            evaluate(&parse_formula("COLUMN(C7)").unwrap(), &snap).unwrap(),
            CellValue::Number(3.0)
        );
    }

    // -- Type coercion --

    #[test]
    fn coerce_bool_to_number() {
        assert_eq!(coerce_to_number(&CellValue::Bool(true)).unwrap(), 1.0);
        assert_eq!(coerce_to_number(&CellValue::Bool(false)).unwrap(), 0.0);
    }

    #[test]
    fn coerce_empty_to_number() {
        assert_eq!(coerce_to_number(&CellValue::Empty).unwrap(), 0.0);
    }

    #[test]
    fn coerce_string_to_number_success() {
        assert_eq!(
            coerce_to_number(&CellValue::String("3.15".to_string())).unwrap(),
            3.15
        );
    }

    #[test]
    fn coerce_string_to_number_fail() {
        assert!(coerce_to_number(&CellValue::String("abc".to_string())).is_err());
    }

    #[test]
    fn coerce_number_to_string() {
        assert_eq!(coerce_to_string(&CellValue::Number(42.0)), "42");
        assert_eq!(coerce_to_string(&CellValue::Number(3.15)), "3.15");
    }

    #[test]
    fn coerce_bool_to_string() {
        assert_eq!(coerce_to_string(&CellValue::Bool(true)), "TRUE");
        assert_eq!(coerce_to_string(&CellValue::Bool(false)), "FALSE");
    }

    #[test]
    fn coerce_number_to_bool() {
        assert!(coerce_to_bool(&CellValue::Number(1.0)).unwrap());
        assert!(!coerce_to_bool(&CellValue::Number(0.0)).unwrap());
    }

    // -- Circular reference detection --

    #[test]
    fn eval_circular_reference() {
        let mut snap = make_snapshot();
        // A1 references itself.
        snap.set_cell(
            "Sheet1",
            1,
            1,
            CellValue::Formula {
                expr: "A1".to_string(),
                result: None,
            },
        );
        let expr = Expr::CellRef(CellReference {
            col: "A".to_string(),
            row: 1,
            abs_col: false,
            abs_row: false,
            sheet: None,
        });
        let result = evaluate(&expr, &snap);
        assert!(result.is_err());
        let err_str = result.unwrap_err().to_string();
        assert!(
            err_str.contains("circular reference"),
            "expected circular reference error, got: {err_str}"
        );
    }

    #[test]
    fn eval_indirect_circular_reference() {
        let mut snap = make_snapshot();
        // A1 = B1, B1 = A1
        snap.set_cell(
            "Sheet1",
            1,
            1,
            CellValue::Formula {
                expr: "B1".to_string(),
                result: None,
            },
        );
        snap.set_cell(
            "Sheet1",
            2,
            1,
            CellValue::Formula {
                expr: "A1".to_string(),
                result: None,
            },
        );
        let expr = Expr::CellRef(CellReference {
            col: "A".to_string(),
            row: 1,
            abs_col: false,
            abs_row: false,
            sheet: None,
        });
        let result = evaluate(&expr, &snap);
        assert!(result.is_err());
        assert!(result
            .unwrap_err()
            .to_string()
            .contains("circular reference"));
    }

    // -- Max depth --

    #[test]
    fn eval_max_depth_exceeded() {
        let snap = make_snapshot();
        // Build a deeply nested expression: ((((... (1) ...))))
        let mut expr = Expr::Number(1.0);
        for _ in 0..1_025 {
            expr = Expr::Paren(Box::new(expr));
        }
        let error = evaluate(&expr, &snap).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.dimension_code(), "nesting_depth");
        assert_eq!((metadata.limit(), metadata.observed()), (1_024, 1_025));
    }

    #[test]
    fn native_recursion_ceiling_is_exact_and_leaves_the_evaluator_usable() {
        let mut snap = make_snapshot();
        // A1 = A2, ..., A4 = A5, A5 = 7: four links of referenced formulas.
        for row in 1..=4 {
            snap.set_cell(
                "Sheet1",
                1,
                row,
                CellValue::Formula {
                    expr: format!("A{}", row + 1),
                    result: None,
                },
            );
        }
        snap.set_cell("Sheet1", 1, 5, CellValue::Number(7.0));
        let nested = |levels: usize| {
            parse_formula(&format!("{}1{}", "SUM(".repeat(levels), ")".repeat(levels))).unwrap()
        };
        // Every call nests an expression frame around a function frame; the
        // innermost 1 is one more expression frame. One level more fails at
        // the function frame that would sit where that last frame was.
        let nesting =
            |levels: u64| (levels + 1) * EXPR_FRAME_WEIGHT + levels * FUNCTION_FRAME_WEIGHT;
        // A link is a cell reference frame and the referenced expression.
        let chain =
            |links: u64| (links + 1) * EXPR_FRAME_WEIGHT + links * CELL_REFERENCE_FRAME_WEIGHT;
        let cases = [
            (
                nested(5),
                nested(6),
                nesting(5),
                nesting(5) + FUNCTION_FRAME_WEIGHT,
            ),
            (
                parse_formula("A2").unwrap(),
                parse_formula("A1").unwrap(),
                chain(3),
                chain(3) + CELL_REFERENCE_FRAME_WEIGHT,
            ),
        ];
        for (at_limit, over, limit, observed) in cases {
            let mut evaluator = Evaluator::new(&snap).with_native_recursion_limit(limit);
            let value = evaluator.eval_expr(&at_limit).unwrap();
            assert!(matches!(value, CellValue::Number(_)), "{at_limit:?}");

            let error = evaluator.eval_expr(&over).unwrap_err();
            let metadata = error.resource_metadata().unwrap();
            assert_eq!(metadata.operation_code(), "formula_calculate");
            assert_eq!(metadata.dimension_code(), "nesting_depth");
            assert_eq!(metadata.stage_code(), Some("calculate"));
            assert_eq!((metadata.limit(), metadata.observed()), (limit, observed));

            // The failed evaluation released its frames, cells, and context.
            assert_eq!(evaluator.eval_expr(&at_limit).unwrap(), value);
            assert_eq!(evaluator.native_depth, 0);
            assert!(evaluator.eval_stack.is_empty() && evaluator.cell_contexts.is_empty());
        }
    }

    // -- Function evaluation --

    #[test]
    fn eval_sum_function() {
        let snap = make_snapshot();
        let expr = parse_formula("SUM(1,2,3)").unwrap();
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Number(6.0));
    }

    #[test]
    fn eval_average_function() {
        let snap = make_snapshot();
        let expr = parse_formula("AVERAGE(10,20,30)").unwrap();
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Number(20.0));
    }

    #[test]
    fn eval_if_true_branch() {
        let snap = make_snapshot();
        let expr = parse_formula("IF(TRUE,10,20)").unwrap();
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Number(10.0));
    }

    #[test]
    fn eval_if_false_branch() {
        let snap = make_snapshot();
        let expr = parse_formula("IF(FALSE,10,20)").unwrap();
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Number(20.0));
    }

    #[test]
    fn eval_unknown_function() {
        let snap = make_snapshot();
        let expr = parse_formula("NONEXISTENT(1)").unwrap();
        let result = evaluate(&expr, &snap);
        assert!(result.is_err());
        assert!(result.unwrap_err().to_string().contains("unknown function"));
    }

    #[test]
    fn eval_nested_functions() {
        let snap = make_snapshot();
        let expr = parse_formula("SUM(1,MAX(2,3))").unwrap();
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Number(4.0));
    }

    #[test]
    fn eval_abs_function() {
        let snap = make_snapshot();
        let expr = parse_formula("ABS(-42)").unwrap();
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Number(42.0));
    }

    #[test]
    fn eval_formula_cell_chain() {
        let mut snap = make_snapshot();
        snap.set_cell("Sheet1", 1, 1, CellValue::Number(10.0));
        snap.set_cell("Sheet1", 2, 1, CellValue::Number(20.0));
        // C1 = A1 + B1
        snap.set_cell(
            "Sheet1",
            3,
            1,
            CellValue::Formula {
                expr: "A1+B1".to_string(),
                result: None,
            },
        );
        let expr = Expr::CellRef(CellReference {
            col: "C".to_string(),
            row: 1,
            abs_col: false,
            abs_row: false,
            sheet: None,
        });
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Number(30.0));
    }

    #[test]
    fn eval_error_propagation_in_binary() {
        let snap = make_snapshot();
        let expr = Expr::BinaryOp {
            op: BinaryOperator::Add,
            left: Box::new(Expr::Error("#VALUE!".to_string())),
            right: Box::new(Expr::Number(1.0)),
        };
        assert_eq!(
            evaluate(&expr, &snap).unwrap(),
            CellValue::Error("#VALUE!".to_string())
        );
    }

    #[test]
    fn eval_parsed_expression() {
        let mut snap = make_snapshot();
        snap.set_cell("Sheet1", 1, 1, CellValue::Number(5.0));
        snap.set_cell("Sheet1", 2, 1, CellValue::Number(3.0));
        let expr = parse_formula("A1*B1+2").unwrap();
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Number(17.0));
    }

    #[test]
    fn eval_comparison_strings() {
        let snap = make_snapshot();
        let expr = Expr::BinaryOp {
            op: BinaryOperator::Lt,
            left: Box::new(Expr::String("abc".to_string())),
            right: Box::new(Expr::String("def".to_string())),
        };
        assert_eq!(evaluate(&expr, &snap).unwrap(), CellValue::Bool(true));
    }

    #[test]
    fn eval_wrong_arg_count() {
        let snap = make_snapshot();
        let expr = parse_formula("ABS(1,2)").unwrap();
        let result = evaluate(&expr, &snap);
        assert!(result.is_err());
        assert!(result.unwrap_err().to_string().contains("expects"));
    }

    #[test]
    fn eval_concat_number_and_string() {
        let snap = make_snapshot();
        let expr = Expr::BinaryOp {
            op: BinaryOperator::Concat,
            left: Box::new(Expr::Number(42.0)),
            right: Box::new(Expr::String(" items".to_string())),
        };
        assert_eq!(
            evaluate(&expr, &snap).unwrap(),
            CellValue::String("42 items".to_string())
        );
    }

    fn coord(sheet: &str, col: u32, row: u32) -> CellCoord {
        CellCoord {
            sheet: sheet.to_string(),
            col,
            row,
        }
    }

    #[test]
    fn test_build_dependency_graph_simple() {
        // A1 = B1 + C1
        let formula_cells = vec![(coord("Sheet1", 1, 1), "B1+C1".to_string())];
        let deps = build_dependency_graph(&formula_cells).unwrap();
        let a1_deps = deps.get(&coord("Sheet1", 1, 1)).unwrap();
        assert!(a1_deps.contains(&coord("Sheet1", 2, 1))); // B1
        assert!(a1_deps.contains(&coord("Sheet1", 3, 1))); // C1
        assert_eq!(a1_deps.len(), 2);
    }

    #[test]
    fn test_build_dependency_graph_range() {
        // A1 = SUM(B1:B5)
        let formula_cells = vec![(coord("Sheet1", 1, 1), "SUM(B1:B5)".to_string())];
        let deps = build_dependency_graph(&formula_cells).unwrap();
        let a1_deps = deps.get(&coord("Sheet1", 1, 1)).unwrap();
        assert_eq!(a1_deps.len(), 5);
        for r in 1..=5 {
            assert!(a1_deps.contains(&coord("Sheet1", 2, r)));
        }
    }

    #[test]
    fn test_build_dependency_graph_cross_sheet() {
        // Sheet1!A1 = Sheet2!B1
        let formula_cells = vec![(coord("Sheet1", 1, 1), "Sheet2!B1".to_string())];
        let deps = build_dependency_graph(&formula_cells).unwrap();
        let a1_deps = deps.get(&coord("Sheet1", 1, 1)).unwrap();
        assert_eq!(a1_deps.len(), 1);
        assert_eq!(a1_deps[0], coord("Sheet2", 2, 1));
    }

    #[test]
    fn test_extract_cell_refs_from_nested_expr() {
        let expr = parse_formula("A1+SUM(B1:B3,C1)").unwrap();
        let budget = FormulaBudget::secure_calculation();
        let refs = extract_cell_refs(&expr, "Sheet1", &budget).unwrap();
        assert!(refs.contains(&coord("Sheet1", 1, 1))); // A1
        assert!(refs.contains(&coord("Sheet1", 2, 1))); // B1
        assert!(refs.contains(&coord("Sheet1", 2, 2))); // B2
        assert!(refs.contains(&coord("Sheet1", 2, 3))); // B3
        assert!(refs.contains(&coord("Sheet1", 3, 1))); // C1
        assert_eq!(refs.len(), 5);
    }

    #[test]
    fn test_topological_sort_linear_chain() {
        // A2 = A1 + 1, A3 = A2 + 1 (A1 is a value, not a formula)
        let formula_cells = vec![coord("Sheet1", 1, 2), coord("Sheet1", 1, 3)];
        let mut deps = HashMap::new();
        deps.insert(coord("Sheet1", 1, 2), vec![coord("Sheet1", 1, 1)]); // A2 depends on A1 (value)
        deps.insert(
            coord("Sheet1", 1, 3),
            vec![coord("Sheet1", 1, 2)], // A3 depends on A2 (formula)
        );
        let sorted = topological_sort(&formula_cells, &deps).unwrap();
        assert_eq!(sorted.len(), 2);
        // A2 must come before A3
        let pos_a2 = sorted
            .iter()
            .position(|c| *c == coord("Sheet1", 1, 2))
            .unwrap();
        let pos_a3 = sorted
            .iter()
            .position(|c| *c == coord("Sheet1", 1, 3))
            .unwrap();
        assert!(pos_a2 < pos_a3);
    }

    #[test]
    fn test_topological_sort_diamond() {
        // A1 = B1 + C1, B1 = D1, C1 = D1
        // D1 is a value, so formula_cells = [A1, B1, C1]
        let formula_cells = vec![
            coord("Sheet1", 1, 1), // A1
            coord("Sheet1", 2, 1), // B1
            coord("Sheet1", 3, 1), // C1
        ];
        let mut deps = HashMap::new();
        deps.insert(
            coord("Sheet1", 1, 1),
            vec![coord("Sheet1", 2, 1), coord("Sheet1", 3, 1)],
        );
        deps.insert(coord("Sheet1", 2, 1), vec![coord("Sheet1", 4, 1)]); // D1 value
        deps.insert(coord("Sheet1", 3, 1), vec![coord("Sheet1", 4, 1)]); // D1 value

        let sorted = topological_sort(&formula_cells, &deps).unwrap();
        assert_eq!(sorted.len(), 3);
        let pos_a1 = sorted
            .iter()
            .position(|c| *c == coord("Sheet1", 1, 1))
            .unwrap();
        let pos_b1 = sorted
            .iter()
            .position(|c| *c == coord("Sheet1", 2, 1))
            .unwrap();
        let pos_c1 = sorted
            .iter()
            .position(|c| *c == coord("Sheet1", 3, 1))
            .unwrap();
        // B1 and C1 must come before A1
        assert!(pos_b1 < pos_a1);
        assert!(pos_c1 < pos_a1);
    }

    #[test]
    fn test_topological_sort_cycle_detection() {
        // A1 = B1, B1 = A1
        let formula_cells = vec![coord("Sheet1", 1, 1), coord("Sheet1", 2, 1)];
        let mut deps = HashMap::new();
        deps.insert(coord("Sheet1", 1, 1), vec![coord("Sheet1", 2, 1)]);
        deps.insert(coord("Sheet1", 2, 1), vec![coord("Sheet1", 1, 1)]);

        let result = topological_sort(&formula_cells, &deps);
        assert!(result.is_err());
        let err_str = result.unwrap_err().to_string();
        assert!(
            err_str.contains("circular reference"),
            "expected circular reference error, got: {err_str}"
        );
    }

    #[test]
    fn test_topological_sort_no_formulas() {
        let formula_cells: Vec<CellCoord> = vec![];
        let deps: HashMap<CellCoord, Vec<CellCoord>> = HashMap::new();
        let sorted = topological_sort(&formula_cells, &deps).unwrap();
        assert!(sorted.is_empty());
    }

    #[test]
    fn test_set_current_sheet() {
        let mut snap = CellSnapshot::new("Sheet1".to_string());
        assert_eq!(snap.current_sheet(), "Sheet1");
        snap.set_current_sheet("Sheet2");
        assert_eq!(snap.current_sheet(), "Sheet2");
    }

    #[test]
    fn coercion_errors_bound_the_echoed_cell_text() {
        let text = format!("{}\u{1b}", "x".repeat(100_000));
        for error in [
            coerce_to_number(&CellValue::String(text.clone())).unwrap_err(),
            coerce_to_bool(&CellValue::String(text)).unwrap_err(),
        ] {
            let message = error.to_string();
            assert!(message.len() < 200, "{message}");
            assert!(message.ends_with("...\" to number") || message.ends_with("...\" to boolean"));
        }
    }

    #[test]
    fn cell_snapshot_storage_keeps_behavior() {
        let mut snap = CellSnapshot::new("Sheet1".to_string());
        assert_eq!(snap.current_sheet(), "Sheet1");
        assert_eq!(snap.get_cell("Sheet1", 1, 1), CellValue::Empty);
        snap.set_cell("Sheet1", 1, 1, CellValue::Number(1.0));
        snap.set_cell("Sheet1", 1, 1, CellValue::Number(2.0));
        snap.set_cell("Sheet2", 1, 1, CellValue::String("b".to_string()));
        snap.set_cell("Sheet1", 3, 2, CellValue::Bool(true));
        assert_eq!(snap.get_cell("Sheet1", 1, 1), CellValue::Number(2.0));
        assert_eq!(
            snap.get_cell("Sheet2", 1, 1),
            CellValue::String("b".to_string())
        );
        assert_eq!(snap.get_cell("Sheet1", 2, 3), CellValue::Empty);
        assert_eq!(snap.get_cell("Sheet3", 1, 1), CellValue::Empty);
        snap.set_current_sheet("Sheet2");
        assert_eq!(snap.current_sheet(), "Sheet2");
        assert_eq!(
            evaluate(&parse_formula("A1").unwrap(), &snap).unwrap(),
            CellValue::String("b".to_string())
        );

        let mut listed = Vec::new();
        let area = CellArea {
            min_col: 1,
            min_row: 1,
            max_col: 3,
            max_row: 2,
        };
        assert_eq!(
            snap.occupied_cells("Sheet1", area, &mut listed).unwrap(),
            OccupiedCells::Listed
        );
        assert_eq!(listed, [(1, 1), (3, 2)]);
        listed.clear();
        let narrow = CellArea {
            min_col: 2,
            max_col: 2,
            ..area
        };
        snap.occupied_cells("Sheet1", narrow, &mut listed).unwrap();
        assert!(listed.is_empty());
    }

    #[test]
    fn a_disordered_listing_reads_like_the_dense_walk() {
        /// Lists the area's cells backwards, twice, plus a position outside.
        struct Disordered(CellSnapshot);
        impl CellDataProvider for Disordered {
            fn get_cell(&self, sheet: &str, col: u32, row: u32) -> CellValue {
                self.0.get_cell(sheet, col, row)
            }
            fn current_sheet(&self) -> &str {
                self.0.current_sheet()
            }
            fn occupied_cells(
                &self,
                sheet: &str,
                area: CellArea,
                out: &mut Vec<(u32, u32)>,
            ) -> Result<OccupiedCells> {
                let mut listed = Vec::new();
                self.0.occupied_cells(sheet, area, &mut listed)?;
                out.extend(listed.iter().rev());
                out.extend(listed.iter().rev());
                out.push((area.max_col + 1, area.max_row));
                Ok(OccupiedCells::Listed)
            }
        }
        let mut snap = CellSnapshot::new("Sheet1".to_string());
        for row in 1..=5_000 {
            if row % 7 == 0 {
                snap.set_cell("Sheet1", 1, row, CellValue::Number(f64::from(row)));
            }
            snap.set_cell("Sheet1", 2, row, CellValue::Number(1.0));
        }
        let provider = Disordered(snap);
        let expected: f64 = (1..=5_000).filter(|row| row % 7 == 0).map(f64::from).sum();
        assert_eq!(
            evaluate(&parse_formula("SUM(A1:A5000)").unwrap(), &provider).unwrap(),
            CellValue::Number(expected)
        );
        assert_eq!(
            evaluate(&parse_formula("MATCH(4998,A1:A5000,0)").unwrap(), &provider).unwrap(),
            CellValue::Number(4_998.0)
        );
    }
}
