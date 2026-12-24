//! Formula evaluation engine.
//!
//! Evaluates parsed formula ASTs against cell data provided through the
//! [`CellDataProvider`] trait. Supports arithmetic, comparison, string
//! concatenation, cell/range references, and built-in function calls.

use std::borrow::Cow;
use std::cell::RefCell;
use std::cmp::{Ordering, Reverse};
use std::collections::{BTreeMap, BinaryHeap, HashMap, HashSet};
use std::sync::Arc;

use crate::cell::CellValue;
use crate::date_serial::DateSystem;
use crate::error::{Echo, Error, Result};
use crate::formula::ast::{
    ArrayConstant, BinaryOperator, CellReference, Expr, InlineStack, ReleaseOnDrop, UnaryOperator,
};
use crate::formula::budget::FormulaBudget;
use crate::formula::filled_cells::FilledCells;
use crate::formula::functions;
use crate::formula::functions::lambda::Locals;
use crate::formula::functions::numbers::Numbers;
use crate::formula::functions::reads::ArgumentRead;
use crate::formula::functions::utf16;
pub(crate) use crate::formula::text_order::{
    compare_text, compare_text_counted, equal_by_character, fold_simple, folded,
};
use crate::formula::value::{
    is_branch, is_measured, may_read_other_cells, passes_range, reads_spread_index, ArrayValue,
    Live, Mode, Operand, MAX_ARRAY_ELEMENTS,
};
use crate::utils::cell_ref::{column_name_to_number, column_number_to_name};
use crate::utils::constants::MAX_ROWS;
use crate::utils::decimal::{general_text, snap15, MAX_PLAIN_TEXT_LEN};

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
    /// The area of one cell, for values that have no place on a sheet.
    pub(crate) const SINGLE: Self = Self {
        min_col: 1,
        min_row: 1,
        max_col: 1,
        max_row: 1,
    };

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

/// The formula of a cell as the file stores it.
pub(crate) struct CellFormulaText {
    /// The text without the equals sign, or `None` when the file has none, as for a
    /// data table.
    pub(crate) text: Option<String>,
    pub(crate) kind: CellFormulaKind,
}

/// How Excel calculates and shows the formula of a cell.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum CellFormulaKind {
    Ordinary,
    /// An array formula, which Excel shows in braces.
    Array,
    /// A formula whose result fills as many cells as it needs.
    Dynamic,
}

/// What an evaluation reads from a workbook besides cell values. Most of all
/// the trees of stored formulas that a cell provider has parsed, so that
/// evaluating them does not parse and charge their text again.
pub(crate) trait ParsedFormulas {
    /// The tree of the formula that the last
    /// [`get_cell`](CellDataProvider::get_cell) call returned, or `None` when
    /// that call did not parse it.
    fn take_parsed(&self) -> Option<ParsedFormula>;

    /// The column and row of the cell with the array formula that fills the cell
    /// `(col, row)` too. `None` for that cell itself, and for one that reads as it
    /// is stored: no array formula fills it, or
    /// [`get_cell`](CellDataProvider::get_cell) has found that SheetKit cannot
    /// calculate the formula. Asked when `get_cell` returns a formula without a
    /// tree, which it does for a cell that waits for its array formula.
    fn array_master(&self, sheet: &str, col: u32, row: u32) -> Option<(u32, u32)> {
        let _ = (sheet, col, row);
        None
    }

    /// The stored result of the formula in a cell, which the evaluation has found
    /// impossible to calculate, or `None` when there is none. The cell reads as
    /// that value from then on.
    fn keep_stored(&self, sheet: &str, col: u32, row: u32) -> Result<Option<CellValue>> {
        let _ = (sheet, col, row);
        Ok(None)
    }

    /// The formula that calculates a cell: its own, or the array formula of another
    /// cell that fills it. `None` when the cell holds none.
    fn cell_formula(&self, sheet: &str, col: u32, row: u32) -> Result<Option<CellFormulaText>> {
        let _ = (sheet, col, row);
        Ok(None)
    }

    /// Whether `row` of `sheet` is hidden.
    fn is_row_hidden(&self, sheet: &str, row: u32) -> bool {
        let _ = (sheet, row);
        false
    }

    /// Whether a filter with criteria is active on `sheet`. Excel then takes
    /// every hidden row of the sheet for one that the filter hides.
    fn is_filtered(&self, sheet: &str) -> bool {
        let _ = sheet;
        false
    }

    /// The names of all sheets in their order.
    fn sheet_names(&self) -> Vec<String> {
        Vec::new()
    }

    /// The defined name `name`, given in any letter case, as the workbook writes it.
    fn defined_name(&self, name: &str) -> Result<Option<String>> {
        let _ = name;
        Ok(None)
    }

    /// The cells that the defined name `name` stands for in a text that INDIRECT
    /// reads for a formula on `sheet`, or `None` when it has no such name or the
    /// name is not simply a reference.
    fn cells_of_name(&self, name: &str, sheet: &str) -> Result<Option<Expr>> {
        let _ = (name, sheet);
        Ok(None)
    }

    /// Puts what they stand for in place of the names and structured references
    /// in `expr`, for a formula at a cell. Returns whether there were any.
    fn resolve_names(&self, expr: &mut Expr, sheet: &str, col: u32, row: u32) -> Result<bool> {
        let _ = (expr, sheet, col, row);
        Ok(false)
    }

    /// Gives the cells their values that `result`, that of the dynamic array formula in
    /// a cell, spills into, and returns the value of that cell: #SPILL! when other
    /// content is in the way. `None` when the result has more cells than SheetKit
    /// fills.
    fn place_spill(
        &self,
        sheet: &str,
        col: u32,
        row: u32,
        result: Operand,
    ) -> Result<Option<CellValue>> {
        let _ = (sheet, col, row);
        Ok(Some(result.shown(0, 0)))
    }

    /// The column and row of the dynamic array formulas in `area` that have no result
    /// yet, so that it is not known which cells they fill.
    fn waiting_spills(&self, sheet: &str, area: CellArea) -> Result<Vec<(u32, u32)>> {
        let _ = (sheet, area);
        Ok(Vec::new())
    }

    /// The cells that `A1#` names for a cell with a formula of its own: those that its
    /// array formula fills now, or the cell alone. A dynamic array that has no result yet
    /// has the cells of its last one, so read the value of the cell first. `None` for a cell
    /// without a formula, also when an array formula fills it.
    fn spill_area(&self, sheet: &str, col: u32, row: u32) -> Result<Option<CellArea>> {
        let _ = (sheet, col, row);
        Ok(None)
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
    let calculation = Calculation::without_result(expr, false).ok_or_else(unmeasured_error)?;
    Evaluator::new(provider).eval_formula(expr, calculation)
}

/// Ranges up to this area are read position by position; larger ones read
/// the provider's listing of occupied cells. A speed choice, not a limit:
/// on filled ranges of a few thousand cells, walking is faster than listing
/// and then reading each listed cell.
pub(crate) const DENSE_WALK_MAX_AREA: u64 = 65_536;

/// What the read of a listed range costs besides its used cells, in cells.
pub(crate) const LISTED_RANGE_CELLS: u64 = 64;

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
    /// The values in place of the entries when they come from an array.
    elements: Option<Elements>,
}

/// The elements of an array in a [`RangeView`], which shares them.
struct Elements {
    array: ArrayValue,
    /// How many elements come before the repeated row, or all that are stored when
    /// none repeats.
    unrepeated: usize,
    /// Whether the last row repeats and is read. The blank rows of a whole column
    /// are such a row in an array that is calculated from it.
    repeats: bool,
}

impl Elements {
    fn unrepeated(&self) -> &[CellValue] {
        self.array
            .values()
            .get(..self.unrepeated)
            .unwrap_or_default()
    }

    /// The repeated row, or nothing.
    fn repeated(&self) -> &[CellValue] {
        let values = self.array.values().get(self.unrepeated..);
        values.filter(|_| self.repeats).unwrap_or_default()
    }

    /// The value at `offset`.
    fn get(&self, offset: u64) -> &CellValue {
        let row = self.repeated();
        let value = match offset.checked_sub(self.unrepeated as u64) {
            None => self.array.values().get(offset as usize),
            Some(offset) => offset
                .checked_rem(row.len() as u64)
                .and_then(|index| row.get(index as usize)),
        };
        value.unwrap_or(&EMPTY_CELL)
    }
}

fn is_filled(value: &&CellValue) -> bool {
    !matches!(value, CellValue::Empty)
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
            elements: None,
        }
    }

    /// The elements of `array`, as if they were cells from A1 on. They are shared, not
    /// copied.
    pub(crate) fn of_array(array: &ArrayValue) -> Result<Self> {
        let columns = array.columns();
        let mut view = Self::new(CellArea {
            min_col: 1,
            min_row: 1,
            max_col: u32::try_from(columns).map_err(|_| range_allocation_error())?,
            max_row: u32::try_from(array.rows()).map_err(|_| range_allocation_error())?,
        });
        let stored = array.values().len();
        let has_repeated = array.rows() > array.stored_rows();
        let mut elements = Elements {
            array: array.clone(),
            unrepeated: if has_repeated {
                stored.saturating_sub(columns)
            } else {
                stored
            },
            repeats: has_repeated,
        };
        elements.repeats = elements.repeated().iter().any(|value| is_filled(&value));
        view.elements = Some(elements);
        Ok(view)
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

    /// The place of the values.
    pub(crate) fn area(&self) -> CellArea {
        self.area
    }

    /// Number of positions, empty ones included.
    pub(crate) fn len(&self) -> u64 {
        self.area.len()
    }

    /// Number of non-empty positions.
    pub(crate) fn non_empty_count(&self) -> u64 {
        self.entry_count() as u64 + self.repeated_count()
    }

    /// Number of non-empty positions before the repeated row.
    pub(crate) fn entry_count(&self) -> usize {
        self.entries.len() + self.unrepeated().iter().filter(is_filled).count()
    }

    /// Number of non-empty positions in the rows that are held once.
    pub(crate) fn repeated_count(&self) -> u64 {
        let (row, times) = self.repeated_row();
        (row.count() as u64).saturating_mul(times)
    }

    /// The elements before the repeated row, blank ones included.
    fn unrepeated(&self) -> &[CellValue] {
        self.elements
            .as_ref()
            .map(Elements::unrepeated)
            .unwrap_or_default()
    }

    /// Number of elements that an array holds for the view, 0 for one of cells.
    pub(crate) fn stored_elements(&self) -> usize {
        self.elements
            .as_ref()
            .map_or(0, |elements| elements.array.values().len())
    }

    /// The non-empty values before the repeated row, in row-major order.
    pub(crate) fn values_before_repeated(&self) -> impl Iterator<Item = &CellValue> {
        let entries = self.entries.iter().map(|(_, value)| value);
        entries.chain(self.unrepeated().iter().filter(is_filled))
    }

    /// The non-empty values of the row that is held once, and how often it occurs; none
    /// and 0 without such a row.
    pub(crate) fn repeated_row(&self) -> (impl Iterator<Item = &CellValue>, u64) {
        let row = self
            .elements
            .as_ref()
            .map(Elements::repeated)
            .unwrap_or_default();
        let places = self.len().saturating_sub(self.unrepeated().len() as u64);
        let times = places.checked_div(row.len() as u64).unwrap_or(0);
        (row.iter().filter(is_filled), times)
    }

    /// The non-empty values in row-major order, those of the repeated row once.
    pub(crate) fn distinct_values(&self) -> impl Iterator<Item = &CellValue> {
        self.values_before_repeated().chain(self.repeated_row().0)
    }

    /// The value at `offset`, or `Empty` when the view holds none.
    pub(crate) fn get(&self, offset: u64) -> &CellValue {
        if let Some(elements) = &self.elements {
            return elements.get(offset);
        }
        match self.entries.binary_search_by_key(&offset, |entry| entry.0) {
            Ok(index) => &self.entries[index].1,
            Err(_) => &EMPTY_CELL,
        }
    }

    /// The non-empty values with their offsets, in row-major order.
    pub(crate) fn non_empty(&self) -> impl Iterator<Item = (u64, &CellValue)> {
        let entries = self.entries.iter().map(|(offset, value)| (*offset, value));
        let elements = self.elements.iter().flat_map(|elements| {
            let row = elements.repeated();
            let more = match row {
                [] => 0,
                _ => self.len().saturating_sub(elements.unrepeated as u64),
            };
            let more = usize::try_from(more).unwrap_or(usize::MAX);
            let values = elements.unrepeated().iter();
            (0..).zip(values.chain(row.iter().cycle().take(more)))
        });
        entries.chain(elements.filter(|(_, value)| is_filled(value)))
    }

    /// The non-empty cells of a range with their offsets, in row-major order.
    /// The view must not be one [`of_array`](Self::of_array).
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
            elements: self.elements.as_ref(),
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
    elements: Option<&'v Elements>,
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
            None => match self.elements {
                Some(elements) => return Some(self.next_element(elements, position)),
                None => self.count,
            },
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

impl<'v> StridedRuns<'v> {
    /// The step at the offset `position` of `elements`.
    fn next_element(&mut self, elements: &'v Elements, position: u64) -> Run<'v> {
        let index = self.next;
        self.next += 1;
        match elements.get(position) {
            CellValue::Empty if !elements.repeats && position >= elements.unrepeated as u64 => {
                self.next = self.count;
                Run::Empty
            }
            CellValue::Empty => Run::Empty,
            value => Run::Value { index, value },
        }
    }
}

/// Keeps the numbers of a range for aggregates, and its first error value.
struct NumberSink<'n> {
    nums: &'n mut Numbers,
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
            self.nums.push(n)?;
        }
        Ok(())
    }

    fn reserve(&mut self, additional: usize) -> Result<()> {
        self.nums.reserve(additional)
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

/// What the evaluator does with error values among a function's arguments.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum ErrorArguments {
    /// The function receives them: it inspects, counts, or matches errors.
    Receive,
    /// The first argument the function evaluates to an error is the result;
    /// arguments it does not evaluate do not count.
    Propagate,
    /// Like [`Propagate`](Self::Propagate), and so is the first error cell
    /// of a range argument the function reads.
    PropagateRanges,
}

/// How the evaluator reads the direct arguments of the function being
/// called.
#[derive(Clone, Copy)]
struct DirectArguments {
    /// The evaluation depth of those arguments.
    depth: usize,
    ranges: ScalarRange,
    errors: ErrorArguments,
}

impl DirectArguments {
    /// No function is being called; no expression is evaluated at depth 0.
    const NONE: Self = Self {
        depth: 0,
        ranges: ScalarRange::Intersect,
        errors: ErrorArguments::Receive,
    };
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
/// of being entered. Where referenced formulas are among the frames,
/// [`Evaluator::resolve_suspended`] then evaluates them one by one.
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

/// Referenced formulas that are evaluated on the native stack inside one
/// another; a longer chain continues on the explicit stack of
/// [`Evaluator::resolve_suspended`]. Keeps a chain of calls within the 2 MiB
/// stack of a Rust thread, also without optimization.
const MAX_NESTED_CELLS: usize = 40;
/// Referenced formulas nested less deeply than this resolve an interrupted
/// chain themselves, so that the formula that reads them, perhaps over a
/// large range, need not start over.
const RESOLVING_CELLS: usize = 16;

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
pub(super) const RANGE_CELL_FRAME_WEIGHT: u64 = 20;
/// Weight of the read of a cell that an array formula of another cell fills, on
/// top of the read of that other cell; no less than a range read.
const ARRAY_MEMBER_FRAME_WEIGHT: u64 = 20;

/// What [`Evaluator::enter_cell`] replaced to evaluate a referenced formula.
struct CellContext {
    /// The native recursion weight charged for the cell.
    weight: u64,
    key: CellKey,
    sheet_override: Option<String>,
    position: (u32, u32),
    in_cell: bool,
    direct_arguments: DirectArguments,
    /// Whether [`Evaluator::resolve_suspended`] evaluates the cell.
    resumed: bool,
}

/// A cell of one evaluation: the index of its sheet in [`SheetNames`],
/// column, and row.
type CellKey = (usize, u32, u32);

/// The sheet names met by one evaluation, numbered in order of appearance so
/// that cell keys need no string.
#[derive(Default)]
struct SheetNames {
    indices: HashMap<String, usize>,
    names: Vec<String>,
}

impl SheetNames {
    /// The index of `sheet`, assigned on first use.
    fn index(&mut self, sheet: &str) -> usize {
        if let Some(&index) = self.indices.get(sheet) {
            return index;
        }
        let index = self.names.len();
        self.names.push(sheet.to_string());
        self.indices.insert(sheet.to_string(), index);
        index
    }
}

/// A cell read by [`Evaluator::enter_cell`]: its value, or its formula to
/// evaluate.
enum CellEntry {
    Value(CellValue),
    Formula(ParsedFormula),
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
///
/// Each referenced formula is evaluated once per top-level expression; later
/// references reuse its result. A chain of referenced formulas may be longer
/// than the nesting limit, which then applies to each formula on its own.
///
/// An evaluation failure that Excel shows in the cell, such as an unknown
/// function or a text operand of `+`, is an error value
/// ([`CellValue::Error`]). `Err` means that the evaluation was abandoned: a
/// resource limit, a circular reference, or an internal failure.
pub struct Evaluator<'a> {
    pub(super) provider: &'a dyn CellDataProvider,
    /// Where the trees of formulas read from `provider` come from, if it
    /// parses them.
    parsed: Option<&'a dyn ParsedFormulas>,
    /// The sheet names behind the keys of the fields below.
    sheets: SheetNames,
    /// The referenced formulas being evaluated, including suspended ones.
    eval_stack: HashSet<CellKey>,
    /// The results of the referenced formulas evaluated so far for the
    /// current top-level expression.
    memo: HashMap<CellKey, CellValue>,
    /// The results of the array formulas over several cells evaluated so far for
    /// the current top-level expression, that one included, by their first cell.
    arrays: HashMap<CellKey, Operand>,
    /// Whether [`eval_root`](Self::eval_root) is running.
    rooted: bool,
    /// What a function could not calculate, which ends the whole formula of the
    /// cell; see [`cannot_calculate`](Self::cannot_calculate).
    uncalculated: RefCell<Option<String>>,
    /// Whether the evaluation is unwinding because it passed a nesting limit.
    pub(super) too_deep: bool,
    /// The referenced formulas that unwinding left unfinished, innermost
    /// first.
    suspended: Vec<CellKey>,
    /// The trees of formulas that unwinding left unfinished, for the next
    /// time each is evaluated.
    trees: HashMap<CellKey, ParsedFormula>,
    /// Whether the next referenced formula is evaluated by
    /// [`resolve_suspended`](Self::resolve_suspended).
    resuming: bool,
    pub(super) depth: usize,
    position: (u32, u32),
    /// Whether `position` is the cell of the formula being evaluated.
    in_cell: bool,
    /// The cell of the provider's sheet that holds the top-level formula, if
    /// reading it is a circular reference.
    own_cell: Option<(u32, u32)>,
    /// The direct arguments of the function being called.
    direct_arguments: DirectArguments,
    /// Whether a direct argument of the function being called was a range
    /// it rejects.
    rejected_range: bool,
    /// Whether the next operator run is a whole formula that ends in `+` or
    /// `-`; see [`settled_sum`].
    whole_sum: bool,
    sheet_override: Option<String>,
    /// What each referenced formula being evaluated replaced: its cell,
    /// and the evaluation context to restore.
    cell_contexts: Vec<CellContext>,
    /// Weighted native recursion of the evaluation; see
    /// [`NATIVE_RECURSION_LIMIT`].
    native_depth: u64,
    /// The ceiling of `native_depth`.
    native_limit: u64,
    /// The system of the date serials that the provider returns.
    date_system: DateSystem,
    /// The evaluator's own budget, or the calculation's, borrowed so that no
    /// counter has to be cloned. Never cloned into an owned copy.
    pub(super) budget: std::borrow::Cow<'a, FormulaBudget>,
    /// The elements that arrays hold, once there was one.
    pub(super) live: Option<Arc<Live>>,
    /// The cells that the array formula being evaluated fills.
    pub(super) filled: CellArea,
    /// The names that LET and LAMBDA declare around the expression being evaluated.
    pub(super) locals: Locals,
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
            parsed: None,
            sheets: SheetNames::default(),
            eval_stack: HashSet::new(),
            memo: HashMap::new(),
            arrays: HashMap::new(),
            rooted: false,
            uncalculated: RefCell::default(),
            too_deep: false,
            suspended: Vec::new(),
            trees: HashMap::new(),
            resuming: false,
            depth: 0,
            position: (1, 1),
            in_cell: false,
            own_cell: None,
            direct_arguments: DirectArguments::NONE,
            rejected_range: false,
            whole_sum: false,
            sheet_override: None,
            cell_contexts: Vec::new(),
            native_depth: 0,
            native_limit: NATIVE_RECURSION_LIMIT,
            date_system: DateSystem::V1900,
            budget,
            live: None,
            filled: CellArea::SINGLE,
            locals: Locals::default(),
        }
    }

    /// Evaluates date functions and date number formats in the date system
    /// `system` instead of the 1900 system.
    ///
    /// The provider's numbers and dates, and the dates that the evaluation
    /// returns, are then serials of that system.
    pub fn with_date_system(mut self, system: DateSystem) -> Self {
        self.date_system = system;
        self
    }

    /// The system of the date serials in this evaluation.
    pub(crate) fn date_system(&self) -> DateSystem {
        self.date_system
    }

    /// The number that the scalar argument `arg` of a function evaluates to.
    #[inline(always)]
    pub(crate) fn eval_number(&mut self, arg: &Expr) -> Result<f64> {
        let value = self.eval_expr(arg)?;
        self.number(&value)
    }

    /// [`coerce_to_number`] with the dates that text spells read as serials of
    /// the workbook's date system.
    #[inline]
    pub(crate) fn number(&self, value: &CellValue) -> Result<f64> {
        match value {
            CellValue::Number(n) | CellValue::Date(n) => Ok(*n),
            _ => number_in(value, self.date_system),
        }
    }

    /// The workbook that the formula belongs to, or `None` when only cell values
    /// are given.
    pub(crate) fn workbook(&self) -> Option<&'a dyn ParsedFormulas> {
        self.parsed
    }

    /// Evaluates the trees that `source`, the evaluator's provider, hands
    /// over with stored formulas instead of parsing their text.
    pub(crate) fn with_parsed_formulas(mut self, source: &'a dyn ParsedFormulas) -> Self {
        self.parsed = Some(source);
        self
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
    pub(super) fn enter_native(&mut self, weight: u64) -> Result<()> {
        let observed = self.native_depth.saturating_add(weight);
        if let Err(error) = self
            .budget
            .check_native_recursion(self.native_limit, observed)
        {
            self.too_deep = true;
            return Err(error);
        }
        self.native_depth = observed;
        Ok(())
    }

    /// Removes the `weight` that [`enter_native`](Self::enter_native) added.
    #[inline]
    pub(super) fn leave_native(&mut self, weight: u64) {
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

    /// Evaluates the formula of the cell `(col, row)` on the provider's sheet:
    /// sets the position, and makes reading that cell a circular reference.
    pub(crate) fn for_cell(mut self, col: u32, row: u32) -> Self {
        self.set_position(col, row);
        self.own_cell = Some((col, row));
        self
    }

    /// The sheet, column, row and value of every referenced formula that the
    /// last top-level expression evaluated, as a calculation stores them.
    pub(crate) fn into_referenced_values(
        self,
    ) -> impl Iterator<Item = (String, u32, u32, CellValue)> {
        let names = self.sheets.names;
        self.memo
            .into_iter()
            .map(move |((sheet, col, row), mut value)| {
                normalize_zero(&mut value);
                (names[sheet].clone(), col, row, value)
            })
    }

    /// Hands over the results of the array formulas over several cells that the last
    /// top-level expression evaluated, that one included, each with the sheet,
    /// column, and row of its first cell.
    pub(crate) fn take_arrays(&mut self) -> Vec<(String, u32, u32, Operand)> {
        if self.arrays.is_empty() {
            return Vec::new();
        }
        let names = &self.sheets.names;
        self.arrays
            .drain()
            .map(|((sheet, col, row), result)| (names[sheet].clone(), col, row, result))
            .collect()
    }

    /// Evaluate an AST expression node.
    ///
    /// A failure that belongs in the cell is returned as an error value, not
    /// as `Err`. Only an argument that a built-in function evaluates to an
    /// error value while the evaluator calls it comes back as
    /// [`Error::FormulaError`]: the function returns it with `?`, and the
    /// evaluator turns it back into the value.
    pub fn eval_expr(&mut self, expr: &Expr) -> Result<CellValue> {
        if self.at_root() {
            return self.eval_root(expr);
        }
        self.enter()?;
        if let Err(error) = self.enter_native(EXPR_FRAME_WEIGHT) {
            self.depth -= 1;
            return Err(error);
        }
        let result = self
            .eval_inner(expr)
            .and_then(|value| self.charge_output(value));
        self.leave_native(EXPR_FRAME_WEIGHT);
        let direct = self.direct_arguments;
        let propagates = direct.depth == self.depth && direct.errors != ErrorArguments::Receive;
        self.depth -= 1;
        match result {
            Ok(CellValue::Error(error)) if propagates => Err(Error::FormulaError(error)),
            result => result,
        }
    }

    /// Evaluates `expr` as a top-level expression: forgets the results of
    /// the previous one, and when a chain of referenced formulas passes a
    /// nesting limit that no formula of the chain could resolve, evaluates
    /// that chain first and starts over.
    #[inline(never)]
    fn eval_root(&mut self, expr: &Expr) -> Result<CellValue> {
        let mut result = self.run_root(expr, |evaluator| evaluator.eval_expr(expr));
        match &mut result {
            Ok(value @ CellValue::Empty) if matches!(expr, Expr::UnaryOp { .. }) => {
                *value = CellValue::Number(0.0);
            }
            Ok(value) => normalize_zero(value),
            Err(_) => {}
        }
        result
    }

    /// The loop of [`eval_root`](Self::eval_root), with `eval` to evaluate
    /// `expr`.
    #[inline(always)]
    pub(super) fn run_root<T>(
        &mut self,
        expr: &Expr,
        mut eval: impl FnMut(&mut Self) -> Result<T>,
    ) -> Result<T> {
        self.memo.clear();
        self.arrays.clear();
        self.suspended.clear();
        self.trees.clear();
        self.uncalculated.take();
        self.too_deep = false;
        self.locals = Locals::default();
        self.rooted = true;
        let result = loop {
            self.whole_sum = is_sum(expr);
            match eval(self) {
                Err(error) if !self.suspended.is_empty() => {
                    if let Err(error) = self.resolve_suspended(error) {
                        break Err(error);
                    }
                }
                result => break result,
            }
        };
        self.rooted = false;
        self.whole_sum = false;
        self.suspended.clear();
        self.trees.clear();
        self.eval_stack.clear();
        // Excel nests the calls of lambdas more deeply than the native stack allows.
        if result.is_err() && self.too_deep && self.locals.is_too_deep {
            self.uncalculated
                .replace(Some("a recursion this deep".to_string()));
        }
        match self.uncalculated.borrow().as_deref() {
            Some(what) => Err(uncalculated_error(Some(what))),
            None => result,
        }
    }

    /// The error with which a function ends the whole formula of the cell, because
    /// SheetKit does not know Excel's result of `what`.
    ///
    /// It is no error value: nothing in the formula can catch it, and the formula
    /// keeps its stored result, which formulas that refer to the cell read.
    #[cold]
    pub(crate) fn cannot_calculate(&self, what: &str) -> Error {
        self.uncalculated.replace(Some(what.to_string()));
        uncalculated_error(Some(what))
    }

    /// Whether the last top-level expression ended with
    /// [`cannot_calculate`](Self::cannot_calculate).
    pub(crate) fn take_uncalculated(&mut self) -> bool {
        self.uncalculated.take().is_some()
    }

    /// The value of the cell `key`, whose formula ended with
    /// [`cannot_calculate`](Self::cannot_calculate): its stored result, or #VALUE!
    /// as for every formula that SheetKit does not calculate.
    #[cold]
    #[inline(never)]
    fn stored_result(&mut self, (sheet, col, row): CellKey) -> Result<CellValue> {
        self.uncalculated.take();
        let stored = match self.parsed {
            Some(source) => source.keep_stored(&self.sheets.names[sheet], col, row)?,
            None => None,
        };
        Ok(stored.unwrap_or_else(|| CellValue::Error("#VALUE!".to_string())))
    }

    /// Whether the next expression is a top-level one.
    #[inline(always)]
    pub(super) fn at_root(&self) -> bool {
        !self.rooted && self.depth == 0 && self.cell_contexts.is_empty()
    }

    /// Whether the operator evaluated next is the last one of its formula, a
    /// `+` or `-`; see [`settled_sum`]. Only the first call tells.
    pub(super) fn take_whole_sum(&mut self) -> bool {
        std::mem::take(&mut self.whole_sum)
    }

    /// Sets what the next [`take_whole_sum`](Self::take_whole_sum) tells.
    pub(super) fn set_whole_sum(&mut self, whole_sum: bool) {
        self.whole_sum = whole_sum;
    }

    /// Evaluates the formula `expr` of a cell as `calculation` tells.
    #[inline(always)]
    pub(crate) fn eval_formula(
        &mut self,
        expr: &Expr,
        calculation: Calculation,
    ) -> Result<CellValue> {
        match calculation {
            Calculation::Scalar => self.eval_expr(expr),
            Calculation::Ordinary => self.eval_array_formula(expr, Mode::Cell),
            Calculation::Array => self.eval_array_formula(expr, Mode::Formula),
            Calculation::Cells(area) => self.eval_filled_cells(expr, area),
            Calculation::Spill => self.eval_spill(expr),
        }
    }

    /// Evaluates the array formula `expr` of the first cell of `area`, which it
    /// fills, and keeps the result for the other cells. Returns the value of the
    /// first cell.
    #[inline(never)]
    fn eval_filled_cells(&mut self, expr: &Expr, area: CellArea) -> Result<CellValue> {
        let result = self.eval_elements(expr, area)?;
        let key = match self.cell_contexts.last() {
            Some(context) => context.key,
            None => {
                let sheet = self.sheets.index(self.provider.current_sheet());
                (sheet, area.min_col, area.min_row)
            }
        };
        let first = result.shown(0, 0);
        self.arrays
            .try_reserve(1)
            .map_err(|_| range_allocation_error())?;
        self.arrays.insert(key, result);
        Ok(first)
    }

    /// Evaluates the dynamic array formula `expr` of a cell and hands every element to
    /// the workbook. Returns the value of the cell.
    #[inline(never)]
    fn eval_spill(&mut self, expr: &Expr) -> Result<CellValue> {
        let result = self.eval_spilled(expr)?;
        let Some(source) = self.parsed else {
            return Ok(result.shown(0, 0));
        };
        let (col, row) = self.position;
        let placed = source.place_spill(self.current_sheet(), col, row, result)?;
        placed.ok_or_else(|| self.cannot_calculate("a spill over this many cells"))
    }

    /// Calculates the dynamic arrays in `area` that have no result yet.
    #[inline(never)]
    pub(super) fn calculate_spills(&mut self, sheet: &str, area: CellArea) -> Result<()> {
        let Some(source) = self.parsed else {
            return Ok(());
        };
        for (col, row) in source.waiting_spills(sheet, area)? {
            self.resolve_cell(sheet, col, row, RANGE_CELL_FRAME_WEIGHT)?;
        }
        Ok(())
    }

    /// Runs `eval` one level deeper, with a native stack frame of `weight`.
    #[inline(always)]
    pub(super) fn nested<T>(
        &mut self,
        weight: u64,
        eval: impl FnOnce(&mut Self) -> Result<T>,
    ) -> Result<T> {
        self.enter()?;
        if let Err(error) = self.enter_native(weight) {
            self.depth -= 1;
            return Err(error);
        }
        let result = eval(self);
        self.leave_native(weight);
        self.depth -= 1;
        result
    }

    /// Calls `body` as the function `builtin`, whose direct arguments are
    /// evaluated one level deeper. A failure that belongs in the cell gives its
    /// error value.
    #[inline(always)]
    pub(super) fn call_builtin<T>(
        &mut self,
        builtin: &functions::Builtin,
        body: impl FnOnce(&mut Self) -> Result<T>,
    ) -> (Result<T>, bool) {
        let arguments = DirectArguments {
            depth: self.depth + 1,
            ranges: builtin.ranges,
            errors: builtin.errors,
        };
        let saved = std::mem::replace(&mut self.direct_arguments, arguments);
        let saved_rejected = std::mem::replace(&mut self.rejected_range, false);
        let result = body(self);
        let rejected = std::mem::replace(&mut self.rejected_range, saved_rejected);
        self.direct_arguments = saved;
        (result, rejected)
    }

    /// Evaluates the referenced formulas in `suspended`, which a nesting
    /// limit interrupted with `error`.
    ///
    /// The formulas wait on an explicit stack, innermost on top, and each
    /// starts at the current depth with the ones above it already evaluated.
    /// One that passes the limit again puts the formulas it was reading on
    /// top. They stay on the cycle stack while they wait, so a cycle longer
    /// than the limit is still reported. When a formula passes the limit
    /// without reading another one, every waiting formula is suspended again
    /// for the next caller, which has more room, and the limit error is
    /// returned.
    fn resolve_suspended(&mut self, mut error: Error) -> Result<()> {
        let mut waiting: Vec<CellKey> = Vec::new();
        loop {
            let mut chain = std::mem::take(&mut self.suspended);
            if let Some(&top) = waiting.last() {
                // The outermost formula of the chain is the one that was
                // being evaluated, which is waiting already.
                chain.pop();
                self.eval_stack.insert(top);
            }
            if chain.is_empty() {
                for key in &waiting {
                    self.eval_stack.remove(key);
                }
                waiting.reverse();
                self.suspended = waiting;
                return Err(error);
            }
            self.too_deep = false;
            waiting
                .try_reserve(chain.len())
                .map_err(|_| range_allocation_error())?;
            for key in chain.into_iter().rev() {
                self.eval_stack.insert(key);
                waiting.push(key);
            }
            loop {
                let Some(&key) = waiting.last() else {
                    return Ok(());
                };
                self.eval_stack.remove(&key);
                match self.resume_cell(key) {
                    Ok(_) => {
                        waiting.pop();
                    }
                    Err(failure) if !self.suspended.is_empty() => {
                        error = failure;
                        break;
                    }
                    Err(failure) => return Err(failure),
                }
            }
        }
    }

    /// The value of the cell `key`, whose formula a nesting limit interrupted
    /// with `error`, after evaluating the interrupted chain. Kept out of line
    /// so that the frame of [`leave_cell`](Self::leave_cell) stays small.
    #[cold]
    #[inline(never)]
    fn resolve_interrupted(&mut self, key: CellKey, error: Error) -> Result<CellValue> {
        self.resolve_suspended(error)?;
        self.memo
            .get(&key)
            .cloned()
            .ok_or_else(|| Error::Internal("interrupted formula has no result".to_string()))
    }

    /// Evaluates the formula of the cell `key` for
    /// [`resolve_suspended`](Self::resolve_suspended).
    #[inline(never)]
    fn resume_cell(&mut self, (sheet, col, row): CellKey) -> Result<CellValue> {
        let sheet = self.sheets.names[sheet].clone();
        self.resuming = true;
        self.resolve_cell(&sheet, col, row, CELL_REFERENCE_FRAME_WEIGHT)
    }

    /// Charges one evaluation step and enters one level deeper, failing at
    /// the recursion limit with the depth unchanged.
    #[inline]
    pub(super) fn enter(&mut self) -> Result<()> {
        self.budget.charge_evaluation_steps(1)?;
        self.depth += 1;
        if let Err(error) = self.budget.check_evaluation_depth(self.depth as u64) {
            self.too_deep = true;
            self.depth -= 1;
            return Err(error);
        }
        Ok(())
    }

    /// Charges the text that `value`, the result of one evaluated node,
    /// holds and returns it.
    #[inline]
    pub(super) fn charge_output(&self, value: CellValue) -> Result<CellValue> {
        self.budget.charge_output_bytes(text_bytes(&value))?;
        Ok(value)
    }

    /// Collect numeric values for aggregate functions such as SUM or AVERAGE.
    ///
    /// Reference arguments (ranges and single-cell references) contribute only
    /// numeric cells (see [`reference_number`]), and so does an INDEX call over
    /// a range, which counts as a reference; empty, boolean, and text cells
    /// are skipped, and an error cell is returned as
    /// [`Error::FormulaError`] once every cell of its range has been read,
    /// which makes it the result of the function. Other arguments are direct values and use
    /// [`coerce_to_number`], so `TRUE` counts as 1 and numeric text is
    /// parsed.
    ///
    /// Inlined into the aggregate functions, so that an argument nesting
    /// another aggregate recurses through one frame fewer.
    #[inline(always)]
    pub fn collect_numbers(&mut self, args: &[Expr]) -> Result<Vec<f64>> {
        let numbers = self.numbers(args)?;
        self.written_out(numbers)
    }

    /// `numbers` one by one, also the repeated ones, of which there can be as many as
    /// an array has elements.
    fn written_out(&self, numbers: Numbers) -> Result<Vec<f64>> {
        let numbers = match numbers.into_unrepeated() {
            Ok(numbers) => return Ok(numbers),
            Err(numbers) => numbers,
        };
        self.charge_written_out(numbers.len())?;
        let mut values = Vec::new();
        values
            .try_reserve_exact(numbers.len() as usize)
            .map_err(|_| range_allocation_error())?;
        values.extend(numbers.iter());
        Ok(values)
    }

    /// Checks and charges `count` values that a function writes one by one into memory
    /// of its own although an array holds them once.
    pub(crate) fn charge_written_out(&self, count: u64) -> Result<()> {
        self.budget
            .check_array_elements(MAX_ARRAY_ELEMENTS, count)?;
        self.charge_elements(count)
    }

    /// The numbers of [`collect_numbers`](Self::collect_numbers), with those in the
    /// repeated rows of arrays held once.
    pub(crate) fn numbers(&mut self, args: &[Expr]) -> Result<Numbers> {
        #[cfg(test)]
        if range_read_mode() == RangeReadMode::Reference {
            return functions::dense_reference::collect_numbers(self, args).map(Numbers::from);
        }
        let mut nums = Numbers::default();
        for arg in args {
            let resolved = self.resolve_index(arg)?;
            let arg = resolved.as_deref().unwrap_or(arg);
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
                Expr::Array(array) => self.collect_elements(array, &mut nums)?,
                Expr::CellRef(_) => {
                    let v = self.eval_expr(arg)?;
                    if let CellValue::Error(error) = v {
                        return Err(Error::FormulaError(error));
                    }
                    if let Some(n) = reference_number(&v) {
                        nums.push(n)?;
                    }
                }
                _ => {
                    let v = self.eval_expr(arg)?;
                    nums.push(self.number(&v)?)?;
                }
            }
        }
        Ok(nums)
    }

    /// Adds the numbers of `array` to `numbers` like those of a range.
    #[inline(never)]
    fn collect_elements(&self, array: &ArrayConstant, numbers: &mut Numbers) -> Result<()> {
        self.charge_walk(array.value())?;
        let view = RangeView::of_array(array.value())?;
        numbers.push_view(&view, |value| match value {
            CellValue::Error(error) => Err(Error::FormulaError(error.clone())),
            value => Ok(reference_number(value)),
        })
    }

    /// The expression that stands for `arg`, an argument that may be a range,
    /// when it is an INDEX call over a range: the range of the cells that
    /// INDEX selects, also when it selects one, or the error it gives. A cell in
    /// parentheses gives the cell, which Excel does not take as a value.
    /// `None` for any other argument, which the caller reads as it is.
    ///
    /// Evaluates the row and column numbers, and nothing else, as arguments
    /// of INDEX one level deeper; the selected cells are charged when the
    /// caller reads the range.
    #[inline(always)]
    pub(crate) fn resolve_index(&mut self, arg: &Expr) -> Result<Option<Box<Expr>>> {
        match arg {
            Expr::Function { name, args } if functions::is_index(name) => self.index_as_range(args),
            Expr::Paren(inner) => Ok(cell_in_parentheses(inner)),
            _ => Ok(None),
        }
    }

    /// Resolves a call of INDEX with the arguments `args` for
    /// [`resolve_index`](Self::resolve_index).
    #[inline(never)]
    fn index_as_range(&mut self, args: &[Expr]) -> Result<Option<Box<Expr>>> {
        const WEIGHT: u64 = EXPR_FRAME_WEIGHT + FUNCTION_FRAME_WEIGHT;
        if !functions::lookup::indexes_range(args) {
            return Ok(None);
        }
        self.enter()?;
        if let Err(error) = self.enter_native(WEIGHT) {
            self.depth -= 1;
            return Err(error);
        }
        let arguments = DirectArguments {
            depth: self.depth + 1,
            ranges: ScalarRange::Intersect,
            errors: ErrorArguments::Propagate,
        };
        let saved = std::mem::replace(&mut self.direct_arguments, arguments);
        let result = functions::lookup::index_range(args, self);
        self.direct_arguments = saved;
        self.leave_native(WEIGHT);
        self.depth -= 1;
        let expr = match result {
            Ok(range) => range,
            Err(error) => match error_into_value(error)? {
                CellValue::Error(code) => Expr::Error(code),
                _ => return Ok(None),
            },
        };
        Ok(Some(Box::new(expr)))
    }

    /// Flatten all arguments into a Vec of CellValues, expanding ranges.
    ///
    /// Every range is materialized with [`expand_range`](Self::expand_range);
    /// the evaluator's own functions read ranges without it.
    #[deprecated(
        since = "1.3.0",
        note = "not used by SheetKit itself; planned for removal in 2.0"
    )]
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
        let sheet = self.range_sheet(start, end)?;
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
        self.check_range_errors(values.iter())?;
        Ok(values)
    }

    /// Fails with the first error among `values`, the cells of a range that
    /// the function being called has read, when that function propagates
    /// error cells ([`ErrorArguments::PropagateRanges`]).
    fn check_range_errors<'v>(
        &self,
        mut values: impl Iterator<Item = &'v CellValue>,
    ) -> Result<()> {
        let direct = self.direct_arguments;
        if direct.errors != ErrorArguments::PropagateRanges || direct.depth != self.depth + 1 {
            return Ok(());
        }
        let error = values.find_map(|value| match value {
            CellValue::Error(error) => Some(error.clone()),
            _ => None,
        });
        match error {
            Some(error) => Err(Error::FormulaError(error)),
            None => Ok(()),
        }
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
        let sheet = self.range_sheet(start, end)?;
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
            self.calculate_spills(&sheet, cells)?;
            match self.provider.occupied_cells(&sheet, cells, &mut positions) {
                Ok(OccupiedCells::Listed) => {}
                Ok(OccupiedCells::Unsupported) => list = false,
                Err(_) => return Err(range_allocation_error()),
            }
        }
        // The blank cells of a large range are not visited and sinks do not hold
        // them; the provider charges the rows that it walked in vain.
        let held = if list && area > DENSE_WALK_MAX_AREA {
            area.min((positions.len() as u64).saturating_add(LISTED_RANGE_CELLS))
        } else {
            area
        };
        self.budget.charge_range_cells(held)?;
        self.budget
            .charge_formula_read_bytes(held.saturating_mul(CELL_VALUE_SLOT_BYTES))?;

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
        self.check_range_errors(view.entries.iter().map(|(_, value)| value))?;
        Ok(view)
    }

    /// The elements of `array` as [`read_range`](Self::read_range) gives the
    /// cells of a range.
    pub(crate) fn read_array(&self, array: &ArrayConstant) -> Result<RangeView> {
        self.charge_walk(array.value())?;
        let view = RangeView::of_array(array.value())?;
        self.check_range_errors(view.distinct_values())?;
        Ok(view)
    }

    /// [`read_array`](Self::read_array) for a sum of products: without the
    /// repeated row when it adds nothing, so that whole columns cost as much as
    /// their used rows. The first error value is returned as `Err`.
    pub(crate) fn read_factors(&self, array: &ArrayConstant) -> Result<RangeView> {
        let mut view = RangeView::of_array(array.value())?;
        if let Some(code) = view.distinct_values().find_map(functions::error_code) {
            return Err(Error::FormulaError(code.to_string()));
        }
        let is_zero = |value: &CellValue| reference_number(value).unwrap_or(0.0) == 0.0;
        if view.repeated_row().0.all(is_zero) {
            if let Some(elements) = &mut view.elements {
                elements.repeats = false;
            }
            self.charge_elements(view.entry_count() as u64)?;
        } else {
            self.charge_walk(array.value())?;
        }
        Ok(view)
    }

    /// [`compare_text`], charged by the characters that it goes through.
    pub(crate) fn compare_texts(&self, a: &str, b: &str) -> Result<Ordering> {
        let (order, work) = compare_text_counted(a, b);
        self.charge_comparison(work)?;
        Ok(order)
    }

    /// The function [`compare_values`], with the charge of [`compare_texts`](Self::compare_texts).
    #[inline]
    pub(crate) fn compare_values(&self, lhs: &CellValue, rhs: &CellValue) -> Result<Ordering> {
        self.compare_charged(lhs, rhs, compare_numbers)
    }

    /// The function [`compare_keys`], with the charge of [`compare_texts`](Self::compare_texts).
    #[inline]
    pub(crate) fn compare_keys(&self, key: &CellValue, lookup: &CellValue) -> Result<Ordering> {
        self.compare_charged(key, lookup, compare_exactly)
    }

    #[inline]
    fn compare_charged(
        &self,
        lhs: &CellValue,
        rhs: &CellValue,
        numbers: impl Fn(f64, f64) -> Ordering,
    ) -> Result<Ordering> {
        let total = std::cell::Cell::new(0);
        let order = compare_with(lhs, rhs, numbers, |a, b| {
            let (order, work) = compare_text_counted(a, b);
            total.set(work);
            order
        });
        self.charge_comparison(total.get())?;
        Ok(order)
    }

    /// Charges a comparison of texts that took `work` units of matching work, which is
    /// none for texts that differ in the first characters.
    #[inline]
    pub(crate) fn charge_comparison(&self, work: u64) -> Result<()> {
        if work > 0 {
            self.budget.charge_match_work(work)?;
        }
        Ok(())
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

    /// The sheet that holds the range from `start` to `end`, or #REF! when
    /// its ends lie on different sheets.
    fn range_sheet(&self, start: &CellReference, end: &CellReference) -> Result<String> {
        if spans_sheets(start, end) {
            return Err(Error::FormulaError("#REF!".to_string()));
        }
        Ok(match start.sheet.as_deref() {
            Some(sheet) => sheet.to_string(),
            None => self.current_sheet().to_string(),
        })
    }

    /// Evaluates `expr` for [`eval_expr`](Self::eval_expr), its only caller,
    /// into which it is inlined so that a nested function call costs one
    /// evaluator frame.
    #[inline(always)]
    fn eval_inner(&mut self, expr: &Expr) -> Result<CellValue> {
        match expr {
            Expr::Number(n) => Ok(finite_number(*n)),
            Expr::String(s) => Ok(CellValue::String(s.clone())),
            Expr::Bool(b) => Ok(CellValue::Bool(*b)),
            Expr::Error(e) => Ok(CellValue::Error(e.clone())),
            Expr::Name(_) => Ok(CellValue::Error("#NAME?".to_string())),
            Expr::Missing => Ok(CellValue::Empty),
            Expr::CellRef(cell_ref) => self.eval_cell_ref(cell_ref),
            Expr::Range { start, end } => {
                #[cfg(test)]
                if range_read_mode() == RangeReadMode::Reference {
                    return functions::dense_reference::scalar_range(self, start, end)
                        .or_else(error_into_value);
                }
                self.range_as_value(start, end)
            }
            Expr::Paren(inner) => self.eval_operators(expr, inner),
            Expr::BinaryOp { left, .. } => self.eval_operators(expr, left),
            Expr::UnaryOp { operand, .. } => self.eval_operators(expr, operand),
            Expr::Function { name, args } => self.eval_function(name, args),
            Expr::Array(_)
            | Expr::ReferenceOp { .. }
            | Expr::Call { .. }
            | Expr::TableRef(_)
            | Expr::SheetSpan(_)
            | Expr::NameValue(_) => Err(uncalculated_error(expr.uncalculated_node())),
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
        let whole_sum = std::mem::take(&mut self.whole_sum);
        self.enter_native(OPERATOR_FRAME_WEIGHT)?;
        let depth = self.depth;
        let result = self.eval_operator_run(root, first, whole_sum);
        if result.is_err() {
            self.depth = depth;
        }
        self.leave_native(OPERATOR_FRAME_WEIGHT);
        result
    }

    /// The walk of [`eval_operators`](Self::eval_operators), leaving the
    /// depth unspecified on an error. With `whole_sum`, `root` is a whole
    /// formula whose result [`settled_sum`] gives.
    fn eval_operator_run(
        &mut self,
        root: &Expr,
        first: &Expr,
        whole_sum: bool,
    ) -> Result<CellValue> {
        let mut operators = InlineStack::new(root);
        let mut operand = first;
        while let Some(inner) = first_operand(operand) {
            self.enter()?;
            operators.push(operand);
            operand = inner;
        }
        let mut value = self.eval_expr(operand)?;
        while let Some(operator) = operators.pop() {
            value = self.apply_operator(operator, value, false)?;
            value = self.charge_output(value)?;
            self.depth -= 1;
        }
        self.apply_operator(root, value, whole_sum)
    }

    /// The value of `operator` given the value of its first operand: the
    /// value itself for parentheses, the unary result, or the binary result
    /// after evaluating the right operand. A right operand that is itself a
    /// parenthesized, unary, or binary node is charged like
    /// [`eval_expr`](Self::eval_expr) and walked directly, so nesting on the
    /// right does not repeat the frame of `eval_expr` per level. A failure
    /// that belongs in the cell becomes the operator's error value here.
    fn apply_operator(
        &mut self,
        operator: &Expr,
        first: CellValue,
        whole_sum: bool,
    ) -> Result<CellValue> {
        match operator {
            Expr::BinaryOp { op, right, .. } => {
                self.enter_native(RIGHT_OPERAND_FRAME_WEIGHT)?;
                let rhs = self.eval_right_operand(right);
                self.leave_native(RIGHT_OPERAND_FRAME_WEIGHT);
                self.apply_binary(*op, &first, &rhs?, whole_sum)
                    .or_else(error_into_value)
            }
            Expr::UnaryOp { op, .. } => self.apply_unary(*op, &first).or_else(error_into_value),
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

    /// The value of a referenced cell, or #REF! when the reference lies
    /// outside the grid. Kept out of line so that the frame of
    /// [`eval_expr`](Self::eval_expr) stays small.
    #[inline(never)]
    fn eval_cell_ref(&mut self, cell_ref: &CellReference) -> Result<CellValue> {
        let provider = self.provider;
        let sheet = match (&cell_ref.sheet, &self.sheet_override) {
            (Some(sheet), _) => Cow::Borrowed(sheet.as_str()),
            (None, Some(sheet)) => Cow::Owned(sheet.clone()),
            (None, None) => Cow::Borrowed(provider.current_sheet()),
        };
        let col = match column_name_to_number(&cell_ref.col) {
            Ok(col) => col,
            Err(error) => return error_into_value(error),
        };
        let row = cell_ref.row;
        self.resolve_cell(&sheet, col, row, CELL_REFERENCE_FRAME_WEIGHT)
    }

    /// A range where one value is expected: every cell is resolved, with the
    /// charges of any range read, then the cell that
    /// [`scalar_range_offset`](Self::scalar_range_offset) picks is returned
    /// (`Empty` when blank), or #VALUE! when it picks none. A range outside
    /// the grid is #REF!. Kept out of line
    /// so that the range read does not grow the frame of every expression
    /// evaluation.
    #[inline(never)]
    fn range_as_value(&mut self, start: &CellReference, end: &CellReference) -> Result<CellValue> {
        let offset = range_area(start, end).and_then(|area| self.scalar_range_offset(area));
        let mut sink = CellAtSink {
            offset,
            value: None,
        };
        if let Err(error) = self.read_range_into(start, end, &mut sink) {
            return error_into_value(error);
        }
        Ok(match offset {
            Some(_) => sink.value.unwrap_or(CellValue::Empty),
            None => CellValue::Error("#VALUE!".to_string()),
        })
    }

    /// The value of the direct argument `arg`, of a range the cell in the row or
    /// column of the formula, in a function that rejects ranges in its other
    /// arguments.
    pub(crate) fn eval_intersected(&mut self, arg: &Expr) -> Result<CellValue> {
        let ranges = self.direct_arguments.ranges;
        self.direct_arguments.ranges = ScalarRange::Intersect;
        let value = self.eval_expr(arg);
        self.direct_arguments.ranges = ranges;
        value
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
        let mode = if self.direct_arguments.depth == self.depth {
            self.direct_arguments.ranges
        } else {
            ScalarRange::Intersect
        };
        match mode {
            ScalarRange::FirstCell => Some(0),
            ScalarRange::Reject => {
                self.rejected_range = true;
                None
            }
            ScalarRange::Intersect => self.intersected_offset(area),
        }
    }

    /// The row-major offset in `area` of the cell in the row and column of the
    /// formula, where an area of one row or one column needs only the other
    /// one; `None` when there is none. Without a formula cell this is the first
    /// cell.
    pub(super) fn intersected_offset(&self, area: CellArea) -> Option<u64> {
        if !self.in_cell {
            return Some(0);
        }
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

    /// Resolve a single cell, following formula values and detecting cycles.
    ///
    /// A referenced formula is evaluated with the referenced cell's sheet and
    /// position as context; the caller's context is restored afterwards on
    /// both success and error. Cycle keys are sheet-qualified. A formula
    /// whose result is blank reads as 0, as a formula cell never holds a
    /// blank. The result is kept for later references of the same top-level
    /// expression.
    ///
    /// Only the evaluation of the referenced formula stays in this frame,
    /// which a chain of formula cells repeats per link; the lookup, the
    /// context switch, and the parse run out of line in
    /// [`enter_cell`](Self::enter_cell).
    #[inline(always)]
    pub(super) fn resolve_cell(
        &mut self,
        sheet: &str,
        col: u32,
        row: u32,
        weight: u64,
    ) -> Result<CellValue> {
        let mut parsed = match self.enter_cell(sheet, col, row, weight)? {
            CellEntry::Value(value) => return Ok(value),
            CellEntry::Formula(parsed) => parsed,
        };
        self.whole_sum = is_sum(&parsed.tree);
        let result = self.eval_formula(&parsed.tree, parsed.calculation);
        self.leave_cell(result, Some(&mut parsed))
    }

    /// Reads the cell for [`resolve_cell`](Self::resolve_cell). A formula
    /// evaluated before is returned as its result, and any other as
    /// [`enter_formula`](Self::enter_formula) describes.
    #[inline(never)]
    fn enter_cell(&mut self, sheet: &str, col: u32, row: u32, weight: u64) -> Result<CellEntry> {
        if self.resuming {
            let key = (self.sheets.index(sheet), col, row);
            if let Some(tree) = self.trees.remove(&key) {
                return self.enter_formula(key, sheet, weight, Ok(tree));
            }
        }
        // Only formulas need a key, so plain range reads build none.
        let text = match self.provider.get_cell(sheet, col, row) {
            CellValue::Formula { expr, .. } => expr,
            other => return Ok(CellEntry::Value(other)),
        };
        let mut tree = self.parsed.and_then(|source| source.take_parsed());
        if let (None, Some(source)) = (&tree, self.parsed) {
            if let Some(master) = source.array_master(sheet, col, row) {
                return self.enter_array_member(sheet, (col, row), master, weight);
            }
        }
        let key = (self.sheets.index(sheet), col, row);
        if let Some(value) = self.memo.get(&key) {
            self.resuming = false;
            self.budget.charge_read_bytes(text_bytes(value))?;
            return Ok(CellEntry::Value(value.clone()));
        }
        if tree.is_none() && !self.trees.is_empty() {
            tree = self.trees.remove(&key);
        }
        self.enter_formula(key, sheet, weight, tree.ok_or(text))
    }

    /// Reads the cell `(col, row)`, which the array formula of the cell `master`
    /// fills, for [`enter_cell`](Self::enter_cell). The formula is evaluated
    /// once for all its cells. When SheetKit cannot calculate it, the provider
    /// knows after the read of `master`, and the cell reads as it is stored.
    #[cold]
    #[inline(never)]
    fn enter_array_member(
        &mut self,
        sheet: &str,
        (col, row): (u32, u32),
        master: (u32, u32),
        weight: u64,
    ) -> Result<CellEntry> {
        let key = (self.sheets.index(sheet), master.0, master.1);
        if !self.arrays.contains_key(&key) {
            let weight = weight.saturating_add(ARRAY_MEMBER_FRAME_WEIGHT);
            self.resolve_cell(sheet, master.0, master.1, weight)?;
        }
        let Some(result) = self.arrays.get(&key) else {
            let master = self
                .parsed
                .and_then(|source| source.array_master(sheet, col, row));
            if master.is_none() {
                return self.enter_cell(sheet, col, row, weight);
            }
            // A dynamic array has given its cells their values.
            return match self.provider.get_cell(sheet, col, row) {
                CellValue::Formula { .. } => Err(Error::Internal(
                    "array formula has no result for its cells".to_string(),
                )),
                value => Ok(CellEntry::Value(value)),
            };
        };
        let (row, column) = (row.saturating_sub(master.1), col.saturating_sub(master.0));
        let value = result.shown(row as usize, column as usize);
        self.budget.charge_read_bytes(text_bytes(&value))?;
        Ok(CellEntry::Value(value))
    }

    /// Starts the evaluation of the formula of the cell `key` on `sheet`,
    /// given its tree or else its text, which is parsed.
    ///
    /// The formula is returned parsed, with the cell's sheet and position as
    /// the context, the cell on the cycle stack, and `weight`, the native
    /// recursion of the caller's frame, charged;
    /// [`leave_cell`](Self::leave_cell) undoes that once it is evaluated. A
    /// failing parse is undone here.
    fn enter_formula(
        &mut self,
        key: CellKey,
        sheet: &str,
        weight: u64,
        formula: std::result::Result<ParsedFormula, String>,
    ) -> Result<CellEntry> {
        let resumed = std::mem::take(&mut self.resuming);
        let (_, col, row) = key;
        let own = self.own_cell == Some((col, row)) && sheet == self.provider.current_sheet();
        if own || self.eval_stack.contains(&key) {
            let col_name = column_number_to_name(col)?;
            return Err(Error::CircularReference {
                cell: format!("{col_name}{row}"),
            });
        }
        if self.rooted && self.cell_contexts.len() >= MAX_NESTED_CELLS {
            self.too_deep = true;
            self.suspend(key, formula.ok())?;
            // Never reported: the chain has room at a lower level.
            return Err(Error::Internal("formula chain interrupted".to_string()));
        }
        if let Err(error) = self.enter_native(weight) {
            self.suspend(key, formula.ok())?;
            return Err(error);
        }
        self.eval_stack.insert(key);
        let context = CellContext {
            weight,
            key,
            sheet_override: self.sheet_override.replace(sheet.to_string()),
            position: std::mem::replace(&mut self.position, (col, row)),
            in_cell: std::mem::replace(&mut self.in_cell, true),
            direct_arguments: std::mem::replace(&mut self.direct_arguments, DirectArguments::NONE),
            resumed,
        };
        self.cell_contexts.push(context);
        let text = match formula {
            Ok(tree) => return Ok(CellEntry::Formula(tree)),
            Err(text) => text,
        };
        match crate::formula::parser::parse_formula_with_budget(&text, &self.budget) {
            Ok(parsed) => {
                let mut tree = ReleaseOnDrop(parsed);
                let calculation = Calculation::without_result(&tree, false).unwrap_or_else(|| {
                    tree = ReleaseOnDrop(Expr::Error("#VALUE!".to_string()));
                    Calculation::Scalar
                });
                Ok(CellEntry::Formula(ParsedFormula { tree, calculation }))
            }
            Err(error) => self.leave_cell(Err(error), None).map(CellEntry::Value),
        }
    }

    /// Restores what [`enter_formula`](Self::enter_formula) replaced for the
    /// innermost referenced formula, and returns the value of its cell given
    /// the `result` of its expression in `formula`.
    ///
    /// The value is kept for later references, charged to the formula's read
    /// window like a cell of a range. A formula interrupted by a nesting
    /// limit is resolved here when it is nested less deeply than
    /// [`RESOLVING_CELLS`], and otherwise recorded for the caller that does;
    /// its tree is then moved out of `formula` to be evaluated again.
    #[inline(never)]
    fn leave_cell(
        &mut self,
        result: Result<CellValue>,
        formula: Option<&mut ParsedFormula>,
    ) -> Result<CellValue> {
        let Some(context) = self.cell_contexts.pop() else {
            return result;
        };
        self.sheet_override = context.sheet_override;
        self.position = context.position;
        self.in_cell = context.in_cell;
        self.direct_arguments = context.direct_arguments;
        self.eval_stack.remove(&context.key);
        self.leave_native(context.weight);
        let result = if self.uncalculated.borrow().is_some() {
            self.stored_result(context.key)
        } else {
            result
        };
        match result {
            Ok(value) => {
                let value = blank_as_zero(value);
                if self.rooted {
                    self.budget.charge_formula_read_bytes(
                        CELL_VALUE_SLOT_BYTES.saturating_add(text_bytes(&value)),
                    )?;
                    self.memo
                        .try_reserve(1)
                        .map_err(|_| range_allocation_error())?;
                    self.memo.insert(context.key, value.clone());
                }
                Ok(value)
            }
            Err(error) => {
                if !self.too_deep {
                    return Err(error);
                }
                let formula = formula.map(|formula| ParsedFormula {
                    tree: ReleaseOnDrop(std::mem::replace(&mut *formula.tree, Expr::Missing)),
                    calculation: formula.calculation,
                });
                self.suspend(context.key, formula)?;
                if self.rooted && !context.resumed && self.cell_contexts.len() < RESOLVING_CELLS {
                    return self.resolve_interrupted(context.key, error);
                }
                Err(error)
            }
        }
    }

    /// Records that a nesting limit kept the formula of the cell `key` from
    /// being evaluated, for [`resolve_suspended`](Self::resolve_suspended),
    /// and keeps its `tree`, if it was parsed, until then.
    #[cold]
    fn suspend(&mut self, key: CellKey, tree: Option<ParsedFormula>) -> Result<()> {
        if self.rooted {
            self.suspended
                .try_reserve(1)
                .map_err(|_| range_allocation_error())?;
            self.suspended.push(key);
            if let Some(tree) = tree {
                self.trees
                    .try_reserve(1)
                    .map_err(|_| range_allocation_error())?;
                self.trees.insert(key, tree);
            }
        }
        Ok(())
    }

    /// The result of the unary `op` applied to the evaluated `value`.
    pub(super) fn apply_unary(&self, op: UnaryOperator, value: &CellValue) -> Result<CellValue> {
        if let CellValue::Error(e) = value {
            return Ok(CellValue::Error(e.clone()));
        }
        match op {
            UnaryOperator::Neg => Ok(CellValue::Number(-self.number(value)?)),
            // Excel leaves the operand of a plus as it is, also text.
            UnaryOperator::Pos => Ok(value.clone()),
            UnaryOperator::Percent => Ok(CellValue::Number(self.number(value)? / 100.0)),
        }
    }

    /// `text`, joined by `&` or CONCATENATE, as a value. Excel leaves out what is
    /// too long for one.
    pub(crate) fn joined_text(&self, mut text: String) -> Result<CellValue> {
        if utf16::is_too_long(&text) {
            let end = utf16::position(&text, utf16::MAX_UNITS);
            if end.is_second {
                return Err(self.cannot_calculate("a text cut inside a character"));
            }
            text.truncate(end.byte);
        }
        Ok(CellValue::String(text))
    }

    /// The result of `lhs op rhs` for already evaluated operands, settled by
    /// [`settled_sum`] with `whole_sum`. Kept out of line so that its locals stay out
    /// of the frame of the operator walk.
    #[inline(never)]
    pub(super) fn apply_binary(
        &self,
        op: BinaryOperator,
        lhs: &CellValue,
        rhs: &CellValue,
        whole_sum: bool,
    ) -> Result<CellValue> {
        // Propagate errors.
        if let CellValue::Error(e) = lhs {
            return Ok(CellValue::Error(e.clone()));
        }
        if let CellValue::Error(e) = rhs {
            return Ok(CellValue::Error(e.clone()));
        }

        match op {
            BinaryOperator::Concat => {
                let ls = coerce_to_string(lhs);
                let rs = coerce_to_string(rhs);
                self.budget.check_output_bytes(
                    u64::try_from(ls.len().saturating_add(rs.len())).unwrap_or(u64::MAX),
                )?;
                self.joined_text(format!("{ls}{rs}"))
            }
            BinaryOperator::Add
            | BinaryOperator::Sub
            | BinaryOperator::Mul
            | BinaryOperator::Div
            | BinaryOperator::Pow => {
                let ln = self.number(lhs)?;
                let rn = self.number(rhs)?;
                let result = match op {
                    BinaryOperator::Add if whole_sum => settled_sum(ln, rn),
                    BinaryOperator::Sub if whole_sum => settled_sum(ln, -rn),
                    BinaryOperator::Add => ln + rn,
                    BinaryOperator::Sub => ln - rn,
                    BinaryOperator::Mul => ln * rn,
                    BinaryOperator::Div => {
                        if rn == 0.0 {
                            return Ok(CellValue::Error("#DIV/0!".to_string()));
                        }
                        ln / rn
                    }
                    BinaryOperator::Pow => return Ok(power(ln, rn)),
                    _ => unreachable!(),
                };
                Ok(finite_number(result))
            }
            BinaryOperator::Eq
            | BinaryOperator::Ne
            | BinaryOperator::Lt
            | BinaryOperator::Le
            | BinaryOperator::Gt
            | BinaryOperator::Ge => {
                let ord = self.compare_values(lhs, rhs)?;
                let result = match op {
                    BinaryOperator::Eq => ord.is_eq(),
                    BinaryOperator::Ne => ord.is_ne(),
                    BinaryOperator::Lt => ord.is_lt(),
                    BinaryOperator::Le => ord.is_le(),
                    BinaryOperator::Gt => ord.is_gt(),
                    BinaryOperator::Ge => ord.is_ge(),
                    _ => unreachable!(),
                };
                Ok(CellValue::Bool(result))
            }
        }
    }

    /// The result of calling the function `name`. An unknown function, a
    /// wrong argument count, and any other failure that belongs in the cell
    /// give its error value, and a result that is not a finite number gives
    /// #NUM!. Inlined into [`eval_expr`](Self::eval_expr) through its only
    /// caller, so that a nested function call costs one evaluator frame.
    #[inline(always)]
    fn eval_function(&mut self, name: &str, args: &[Expr]) -> Result<CellValue> {
        let Some(builtin) = functions::resolve_function(name) else {
            return error_into_value(Error::UnknownFunction {
                name: name.to_string(),
            });
        };
        #[cfg(test)]
        let builtin = match range_read_mode() {
            RangeReadMode::Reference => functions::dense_reference::substitute(name, builtin),
            _ => builtin,
        };
        self.enter_native(FUNCTION_FRAME_WEIGHT)?;
        let (result, rejected) =
            self.call_builtin(&builtin, |evaluator| (builtin.func)(args, evaluator));
        self.leave_native(FUNCTION_FRAME_WEIGHT);
        function_value(result, rejected)
    }
}

/// The cell that `expr`, the inside of parentheses, stands for, if it is one.
fn cell_in_parentheses(mut expr: &Expr) -> Option<Box<Expr>> {
    while let Expr::Paren(inner) = expr {
        expr = inner;
    }
    matches!(expr, Expr::CellRef(_)).then(|| Box::new(expr.clone()))
}

/// The failure of a formula that contains `node`, an
/// [`Expr::uncalculated_node`]. It abandons the evaluation, so that no function
/// takes it for an error value.
#[cold]
#[inline(never)]
pub(crate) fn uncalculated_error(node: Option<&str>) -> Error {
    Error::Internal(format!(
        "SheetKit does not calculate formulas with {}",
        node.unwrap_or("this syntax")
    ))
}

/// The error for a formula whose result in Excel is not known, because nobody has
/// measured this combination of functions, arrays, and references.
#[cold]
pub(crate) fn unmeasured_error() -> Error {
    uncalculated_error(Some("this combination of arrays, ranges, and functions"))
}

/// Turns -0 into 0, the only zero that Excel stores. Within a formula -0 may
/// occur: no operator or function tells it from 0. Adding 0 changes no other
/// number.
pub(super) fn normalize_zero(value: &mut CellValue) {
    if let CellValue::Number(n) | CellValue::Date(n) = value {
        *n += 0.0;
    }
}

/// The value of a function call given the `result` of the function body and
/// whether a direct argument was a range it rejects.
#[inline]
pub(super) fn function_value(result: Result<CellValue>, rejected: bool) -> Result<CellValue> {
    let value = match result {
        Ok(value) => value,
        Err(error) => error_into_value(error)?,
    };
    if rejected {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    }
    Ok(match value {
        CellValue::Number(n) | CellValue::Date(n) if !n.is_finite() => finite_number(n),
        value => value,
    })
}

/// The cell error an evaluation failure maps to, or `None` when it must
/// abort the calculation: a resource limit, a circular reference, or an
/// internal failure.
pub(crate) fn cell_error_code(error: &Error) -> Option<&'static str> {
    const CODES: [&str; 7] = [
        "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A",
    ];
    match error {
        Error::FormulaError(message) => Some(
            CODES
                .into_iter()
                .find(|code| code == message)
                .unwrap_or("#VALUE!"),
        ),
        Error::UnknownFunction { .. } => Some("#NAME?"),
        Error::WrongArgCount { .. } => Some("#VALUE!"),
        Error::InvalidCellReference(_)
        | Error::InvalidRowNumber(_)
        | Error::InvalidColumnNumber(_)
        | Error::InvalidReference { .. } => Some("#REF!"),
        _ => None,
    }
}

/// Turns a failure into the error value it maps to
/// ([`cell_error_code`]), or returns it when it must abort. An error value
/// that a function passed on keeps its code, also one that
/// [`cell_error_code`] does not list, such as #SPILL!.
#[cold]
pub(super) fn error_into_value(error: Error) -> Result<CellValue> {
    match error {
        Error::FormulaError(code)
            if code.starts_with('#') && !code.contains(char::is_whitespace) =>
        {
            Ok(CellValue::Error(code))
        }
        error => match cell_error_code(&error) {
            Some(code) => Ok(CellValue::Error(code.to_string())),
            None => Err(error),
        },
    }
}

/// What functions and names that nothing defines mean for the calculation of a
/// formula.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Unknown {
    /// The formula is not calculated and keeps its stored result, which may come
    /// from something that only Excel knows.
    Reject,
    /// They are #NAME?.
    NameError,
}

/// How the evaluator calculates a formula that belongs to a cell.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Calculation {
    /// Every part of it gives one value or is a range that a function reads.
    Scalar,
    /// An ordinary formula in which arrays or calculated references occur.
    Ordinary,
    /// An array formula in one cell.
    Array,
    /// An array formula that fills these cells, more than one.
    Cells(CellArea),
    /// A dynamic array formula, whose result fills as many cells as it needs.
    Spill,
}

impl Calculation {
    /// How to calculate the parsed formula `expr`, an array formula if `array`,
    /// or `None` when SheetKit cannot.
    ///
    /// SheetKit calculates only what Excel was measured to calculate the same
    /// way; see [`scalar_support`] and [`is_measured`].
    pub(crate) fn of(expr: &Expr, array: bool) -> Option<Self> {
        Self::with_unknown(expr, array, Unknown::Reject)
    }

    /// [`of`](Self::of) for a formula that has no stored result to keep: unknown
    /// functions and names in it are #NAME?, as in Excel.
    pub(crate) fn without_result(expr: &Expr, array: bool) -> Option<Self> {
        Self::with_unknown(expr, array, Unknown::NameError)
    }

    fn with_unknown(expr: &Expr, array: bool, unknown: Unknown) -> Option<Self> {
        let scalar = scalar_support(expr, array, unknown);
        if scalar == Ok(Cells::Direct) {
            return Some(Self::Scalar);
        }
        let (mode, other) = match array {
            true => (Mode::Formula, Self::Array),
            false => (Mode::Cell, Self::Ordinary),
        };
        if is_measured(expr, mode, unknown) {
            return Some(other);
        }
        scalar.is_ok().then_some(Self::Scalar)
    }

    /// How to calculate the parsed array formula `expr`, which fills `area`, more
    /// than one cell, or `None` when SheetKit cannot.
    pub(crate) fn of_cells(expr: &Expr, area: CellArea, unknown: Unknown) -> Option<Self> {
        (is_measured(expr, Mode::Cells, unknown) && !reads_spread_index(expr))
            .then_some(Self::Cells(area))
    }

    /// How to calculate the parsed dynamic array formula `expr`, or `None` when SheetKit
    /// cannot. One that always gives one value is calculated as such only if `is_single`,
    /// that is, if it fills one cell already.
    pub(crate) fn of_spill(expr: &Expr, is_single: bool, unknown: Unknown) -> Option<Self> {
        if is_single && scalar_support(expr, true, unknown) == Ok(Cells::Direct) {
            return Some(Self::Scalar);
        }
        is_measured(expr, Mode::Cells, unknown).then_some(Self::Spill)
    }

    /// The cells that the formula fills when they are more than one.
    pub(crate) fn filled_area(self) -> Option<CellArea> {
        match self {
            Self::Cells(area) => Some(area),
            _ => None,
        }
    }
}

/// A formula of a cell, parsed and classified.
pub(crate) struct ParsedFormula {
    pub(crate) tree: ReleaseOnDrop<Expr>,
    pub(crate) calculation: Calculation,
}

/// How the functions of a formula that reads ranges get single cells.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Cells {
    /// As they are written.
    Direct,
    /// Also from IF or a similar function. SUM and others skip a text or a logical
    /// value there, as in a cell that they are given directly, which only the
    /// calculation with references does.
    Selected,
}

/// Where [`scalar_support`] meets an expression.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Place {
    /// One value is expected; a range gives one cell (implicit intersection).
    Value,
    /// The argument of a parameter that reads a whole range.
    Range,
    /// Inside an expression that stands for such an argument: parentheses,
    /// or what IF returns. Excel reads a range here whole, but the evaluator
    /// would pick one cell.
    PassedRange,
    /// Excel calculates the expression for every cell of its ranges.
    Array,
}

/// Whether SheetKit can calculate the parsed formula `expr` with one value at a
/// time, or as an error why it cannot. `array` tells that it is an array formula.
///
/// Reports unknown functions, defined names, references outside the grid, and
/// expressions that Excel calculates as an array where the evaluator would use
/// one cell of a range. A `#NAME?` literal is an error value and no name. The
/// array expressions are, besides those of an array formula, the arguments
/// that Excel calculates as an array in any formula, such as the lookup vector
/// of LOOKUP, and a range that parentheses, IF, IFS, CHOOSE, or SWITCH pass on
/// to a function that reads ranges. So is every [`Expr::uncalculated_node`].
/// `unknown` tells whether unknown functions and names are among them.
fn scalar_support(
    expr: &Expr,
    array: bool,
    unknown: Unknown,
) -> std::result::Result<Cells, &'static str> {
    const ARRAY: std::result::Result<Cells, &str> = Err("array evaluation");
    fn outside_grid(cell: &CellReference) -> bool {
        !(1..=MAX_ROWS).contains(&cell.row) || column_name_to_number(&cell.col).is_err()
    }
    let root = (expr, if array { Place::Array } else { Place::Value });
    let mut cells = Cells::Direct;
    let mut stack = InlineStack::new(root);
    stack.push(root);
    while let Some((expr, place)) = stack.pop() {
        match expr {
            Expr::Function { name, args } => {
                let name = functions::plain_name(name);
                let Some(builtin) = functions::builtin(&name) else {
                    if unknown == Unknown::NameError {
                        continue;
                    }
                    return Err("unknown function");
                };
                if builtin.gives_array {
                    return ARRAY;
                }
                // The number of an area, which only the array calculation knows.
                if name == "INDEX" && args.len() > 3 {
                    return ARRAY;
                }
                // Inside an argument all cells that they give are used.
                if matches!(&*name, "IFS" | "SWITCH") && args.iter().any(passes_cells) {
                    return ARRAY;
                }
                if name == "INDEX"
                    && matches!(place, Place::PassedRange | Place::Array)
                    && args.iter().skip(1).any(selects_whole_line)
                {
                    return ARRAY;
                }
                if place != Place::Value
                    && is_branch(expr)
                    && args.iter().skip(1).any(is_single_cell)
                {
                    cells = Cells::Selected;
                }
                for (index, arg) in args.iter().enumerate() {
                    match argument_place(builtin.parameters.get(index), arg, place) {
                        Some(place) => stack.push((arg, place)),
                        None => return ARRAY,
                    }
                }
            }
            Expr::Name(_) if unknown == Unknown::NameError => {}
            Expr::Name(_) => return Err("defined name"),
            Expr::CellRef(cell) if outside_grid(cell) => {
                return Err("defined name or reference outside the grid");
            }
            Expr::Range { start, end } if outside_grid(start) || outside_grid(end) => {
                return Err("defined name or reference outside the grid");
            }
            Expr::Range { .. } if matches!(place, Place::PassedRange | Place::Array) => {
                return ARRAY;
            }
            Expr::BinaryOp { left, right, .. } => {
                let place = operand_place(place);
                stack.push((left, place));
                stack.push((right, place));
            }
            Expr::UnaryOp { operand, .. } => stack.push((operand, operand_place(place))),
            Expr::Paren(inner) => stack.push((inner, passed_place(place))),
            expr => {
                if let Some(node) = expr.uncalculated_node() {
                    return Err(node);
                }
            }
        }
    }
    Ok(cells)
}

/// Whether `expr` is a cell, also in parentheses.
fn is_single_cell(mut expr: &Expr) -> bool {
    while let Expr::Paren(inner) = expr {
        expr = inner;
    }
    matches!(expr, Expr::CellRef(_))
}

/// The place of the operands of an operator at `place`.
fn operand_place(place: Place) -> Place {
    match place {
        Place::Array => Place::Array,
        _ => Place::Value,
    }
}

/// The place of an expression whose value the expression at `place` returns.
fn passed_place(place: Place) -> Place {
    match place {
        Place::Range => Place::PassedRange,
        place => place,
    }
}

/// The place of `arg`, the argument that `parameter` of a function called at
/// `place` takes, or `None` when the evaluator cannot use it.
fn argument_place(parameter: functions::Parameter, arg: &Expr, place: Place) -> Option<Place> {
    use functions::{Parameter, RangeParameter};

    // These functions tell a reference from a value.
    if matches!(parameter, Parameter::FirstCell | Parameter::NoReference) && passes_range(arg) {
        return None;
    }
    let Some(parameter) = parameter.reads_range() else {
        return Some(if parameter == Parameter::Passes {
            passed_place(place)
        } else {
            operand_place(place)
        });
    };
    let is_index = matches!(arg, Expr::Function { name, .. } if functions::is_index(name));
    let is_range = match arg {
        Expr::Range { .. } | Expr::Error(_) | Expr::Name(_) => true,
        Expr::CellRef(_) if parameter == RangeParameter::Table => true,
        _ => is_index && place != Place::Array,
    };
    match parameter {
        RangeParameter::Position if place == Place::Array => Some(Place::Array),
        _ if is_range => Some(Place::Range),
        RangeParameter::Table if !is_index => None,
        RangeParameter::Array => Some(Place::Array),
        _ if place == Place::Array => Some(Place::Array),
        _ => Some(Place::Range),
    }
}

/// Whether `expr` is a range, or returns one as IF or INDEX can.
fn passes_cells(expr: &Expr) -> bool {
    let mut stack = vec![expr];
    while let Some(expr) = stack.pop() {
        match expr {
            Expr::Range { .. } => return true,
            Expr::Paren(inner) => stack.push(inner),
            Expr::Function { name, args } if functions::is_index(name) => {
                if args.iter().skip(1).any(selects_whole_line) {
                    return true;
                }
            }
            Expr::Function { args, .. } if is_branch(expr) => stack.extend(args),
            _ => {}
        }
    }
    false
}

/// Whether `number`, a row or column number of INDEX, can select every row or
/// column.
fn selects_whole_line(number: &Expr) -> bool {
    match number {
        Expr::Number(number) => *number < 1.0,
        // Gives at least 1.
        Expr::Function { name, .. } => !matches!(&*functions::plain_name(name), "MATCH" | "XMATCH"),
        Expr::Paren(inner) => selects_whole_line(inner),
        _ => true,
    }
}

/// Bytes of the text that `value` holds.
#[inline]
pub(super) fn text_bytes(value: &CellValue) -> u64 {
    match value {
        CellValue::String(text) | CellValue::Error(text) => text.len() as u64,
        CellValue::RichString(runs) => runs
            .iter()
            .map(|run| run.text.len() as u64)
            .fold(0_u64, u64::saturating_add),
        _ => 0,
    }
}

/// `value` as a number result, or #NUM! when no cell can hold it (NaN and
/// infinities).
#[inline]
pub(crate) fn finite_number(value: f64) -> CellValue {
    if value.is_finite() {
        CellValue::Number(value)
    } else {
        CellValue::Error("#NUM!".to_string())
    }
}

/// `base` raised to `exponent` as Excel's `^` and POWER give it: 0^0 and
/// results that are not real numbers or overflow are #NUM!, and 0 to a
/// negative power is #DIV/0!. A negative base has a real result when the
/// exponent is a whole number or the reciprocal of an odd one, such as 1/3.
pub(crate) fn power(base: f64, exponent: f64) -> CellValue {
    if base == 0.0 && exponent < 0.0 {
        return CellValue::Error("#DIV/0!".to_string());
    }
    if base == 0.0 && exponent == 0.0 {
        return CellValue::Error("#NUM!".to_string());
    }
    if base < 0.0 && exponent.fract() != 0.0 && is_odd_reciprocal(exponent) {
        return finite_number(-(-base).powf(exponent));
    }
    finite_number(base.powf(exponent))
}

/// Whether `exponent` is 1 divided by an odd whole number, up to the error of
/// an exponent written with 15 digits.
fn is_odd_reciprocal(exponent: f64) -> bool {
    let root = 1.0 / exponent;
    let whole = root.round();
    whole % 2.0 != 0.0 && (root - whole).abs() <= 1e-14 * whole.abs()
}

/// Whether `expr` is an addition or subtraction, not one in parentheses.
pub(super) fn is_sum(expr: &Expr) -> bool {
    matches!(
        expr,
        Expr::BinaryOp {
            op: BinaryOperator::Add | BinaryOperator::Sub,
            ..
        }
    )
}

/// `a + b`, or 0 when the two cancel out to a rounding error: when the binary
/// exponent of the sum is at least 50 below that of the larger operand.
///
/// Excel does this for the operator that a formula ends in and for the results
/// of SUM and AVERAGE, but not for the operators inside a formula.
#[inline]
pub(crate) fn settled_sum(a: f64, b: f64) -> f64 {
    let exponent = |number: f64| (number.to_bits() >> 52) & 0x7ff;
    let sum = a + b;
    if exponent(sum) + 50 <= exponent(a).max(exponent(b)) {
        return 0.0;
    }
    sum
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

/// Whether the range from `start` to `end` is no range on one sheet: its ends
/// name different sheets, or only the second one names a sheet. Excel writes
/// the sheet of a range before its first cell; `Q1:Q4!A1` is the cell A1 of
/// every sheet from Q1 to Q4.
#[inline]
pub(crate) fn spans_sheets(start: &CellReference, end: &CellReference) -> bool {
    match (&start.sheet, &end.sheet) {
        (_, None) => false,
        (None, Some(_)) => true,
        (Some(start), Some(end)) => !crate::sheet::sheet_names_equal(start, end),
    }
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

/// Coerce a CellValue to f64. Booleans become 0/1, empty becomes 0, and text
/// becomes the number, percentage, amount in dollars, fraction, date, or time
/// that it spells. Other text yields an error, also what `f64` reads as NaN or
/// an infinity, such as "nan", "inf", and "1e999".
///
/// The forms of text do not depend on the computer: `.` is the decimal point,
/// `,` groups thousands, and dates are `2024-01-31`, `01/31/2024`, or
/// `31 Jan 2024`. A date becomes its serial in the 1900 date system.
pub fn coerce_to_number(value: &CellValue) -> Result<f64> {
    number_in(value, DateSystem::V1900)
}

/// [`coerce_to_number`] with dates as serials of `system`.
fn number_in(value: &CellValue, system: DateSystem) -> Result<f64> {
    match value {
        CellValue::Number(n) => Ok(*n),
        CellValue::Date(n) => Ok(*n),
        CellValue::Bool(b) => Ok(if *b { 1.0 } else { 0.0 }),
        CellValue::Empty => Ok(0.0),
        CellValue::String(s) => text_to_number(s, system),
        CellValue::Error(e) => Err(Error::FormulaError(e.clone())),
        CellValue::Formula { result, .. } => {
            if let Some(ref inner) = result {
                number_in(inner, system)
            } else {
                Ok(0.0)
            }
        }
        CellValue::RichString(runs) => {
            text_to_number(&crate::rich_text::rich_text_to_plain(runs), system)
        }
    }
}

/// The finite number that `text` spells.
fn text_to_number(text: &str, system: DateSystem) -> Result<f64> {
    match functions::conversion::text_number(text, system) {
        Some(number) => Ok(number),
        None => Err(Error::FormulaError(format!(
            "cannot convert \"{}\" to number",
            Echo(text)
        ))),
    }
}

/// Coerce a CellValue to a string. Numbers and dates use at most 15
/// significant digits, in scientific notation when the plain text would be
/// longer than 20 characters besides the sign.
pub fn coerce_to_string(value: &CellValue) -> String {
    match value {
        CellValue::String(s) => s.clone(),
        CellValue::Number(n) | CellValue::Date(n) => number_text(*n),
        CellValue::Bool(b) => {
            if *b {
                "TRUE".to_string()
            } else {
                "FALSE".to_string()
            }
        }
        CellValue::Empty => String::new(),
        CellValue::Error(e) => e.clone(),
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

/// The text of `number` as [`general_text`] gives it, without its decimal
/// rounding for the numbers that need none.
fn number_text(number: f64) -> String {
    let magnitude = number.abs();
    if number.fract() == 0.0 && magnitude < 1e15 {
        return (number as i64).to_string();
    }
    if (1e-9..1e15).contains(&magnitude) {
        // The shortest text that reads back as the number. With 15 digits or
        // fewer it is also the number rounded to 15 digits, and with 20
        // characters or fewer it needs no scientific notation.
        let shortest = number.to_string();
        let digits = shortest
            .bytes()
            .skip_while(|byte| matches!(byte, b'-' | b'0' | b'.'))
            .filter(u8::is_ascii_digit)
            .count();
        let length = shortest.trim_start_matches('-').len();
        if digits <= 15 && length <= MAX_PLAIN_TEXT_LEN {
            return shortest;
        }
    }
    general_text(number)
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
/// numbers and dates compare as numbers of 15 significant digits, text
/// compares without regard to Unicode case, and mixed types rank as: empty <
/// number < string < bool. Empty compares as 0 with a number, as "" with
/// text, and as FALSE with a boolean.
pub fn compare_values(lhs: &CellValue, rhs: &CellValue) -> Ordering {
    compare_with(lhs, rhs, compare_numbers, compare_text)
}

/// Compares the key of a lookup table with the lookup value as
/// [`compare_values`] does, but numbers by their exact `f64` values: Excel
/// lookups tell 0.3 from 0.1+0.2, which `=` does not.
pub(crate) fn compare_keys(key: &CellValue, lookup: &CellValue) -> Ordering {
    compare_with(key, lookup, compare_exactly, compare_text)
}

fn compare_exactly(a: f64, b: f64) -> Ordering {
    a.partial_cmp(&b).unwrap_or(Ordering::Equal)
}

/// [`compare_values`] with the order of two numbers given by `numbers` and that of two
/// texts by `texts`.
fn compare_with(
    lhs: &CellValue,
    rhs: &CellValue,
    numbers: impl Fn(f64, f64) -> Ordering,
    texts: impl Fn(&str, &str) -> Ordering,
) -> Ordering {
    fn type_rank(v: &CellValue) -> u8 {
        match v {
            CellValue::Empty | CellValue::Formula { .. } => 0,
            CellValue::Number(_) | CellValue::Date(_) => 1,
            CellValue::String(_) | CellValue::RichString(_) => 2,
            CellValue::Bool(_) => 3,
            CellValue::Error(_) => 4,
        }
    }
    /// The text of a string cell, and "" for a blank one.
    fn text(v: &CellValue) -> Cow<'_, str> {
        match v {
            CellValue::String(text) => Cow::Borrowed(text),
            CellValue::RichString(runs) => Cow::Owned(crate::rich_text::rich_text_to_plain(runs)),
            _ => Cow::Borrowed(""),
        }
    }
    /// The value a formula cell holds.
    fn cached(result: &Option<Box<CellValue>>) -> &CellValue {
        result.as_deref().unwrap_or(&EMPTY_CELL)
    }

    match (lhs, rhs) {
        (CellValue::Number(a) | CellValue::Date(a), CellValue::Number(b) | CellValue::Date(b)) => {
            numbers(*a, *b)
        }
        (CellValue::String(a), CellValue::String(b)) => texts(a, b),
        (CellValue::Formula { result, .. }, _) => compare_with(cached(result), rhs, numbers, texts),
        (_, CellValue::Formula { result, .. }) => compare_with(lhs, cached(result), numbers, texts),
        (CellValue::Empty, CellValue::Number(n) | CellValue::Date(n)) => numbers(0.0, *n),
        (CellValue::Number(n) | CellValue::Date(n), CellValue::Empty) => numbers(*n, 0.0),
        (CellValue::Empty, CellValue::Bool(b)) => false.cmp(b),
        (CellValue::Bool(b), CellValue::Empty) => b.cmp(&false),
        (CellValue::Bool(a), CellValue::Bool(b)) => a.cmp(b),
        (
            CellValue::Empty | CellValue::String(_) | CellValue::RichString(_),
            CellValue::Empty | CellValue::String(_) | CellValue::RichString(_),
        ) => texts(&text(lhs), &text(rhs)),
        _ => type_rank(lhs).cmp(&type_rank(rhs)),
    }
}

/// Orders two numbers after rounding both to 15 significant digits, the
/// precision Excel compares at. For callers of [`compare_values`] that have
/// converted their operands already.
#[inline]
pub(crate) fn compare_numbers(a: f64, b: f64) -> Ordering {
    // One unit of the 15th digit is at most 1e-14 of the value, so numbers
    // further apart round to different ones in the same order.
    if a == b || (a - b).abs() > 1e-14 * a.abs().max(b.abs()) {
        return a.partial_cmp(&b).unwrap_or(Ordering::Equal);
    }
    snap15(a).partial_cmp(&snap15(b)).unwrap_or(Ordering::Equal)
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
    /// The cells of the array formulas over several cells, which are not in
    /// `cells`, with the index of each formula.
    arrays: FilledCells<u32>,
}

impl SheetFormulaIndex {
    fn find(&self, col: u32, row: u32) -> Option<u32> {
        self.cells
            .binary_search_by(|&(c, r, _)| (c, r).cmp(&(col, row)))
            .ok()
            .map(|pos| self.cells[pos].2)
    }

    /// Calls `visit` with every array formula over several cells that fills a cell
    /// of `area`. Charges one unit each to `budget`, and one for every 64 areas that
    /// the search compared.
    fn visit_arrays(
        &self,
        area: CellArea,
        budget: Option<&FormulaBudget>,
        mut visit: impl FnMut(u32),
    ) -> Result<()> {
        if self.arrays.is_empty() {
            return Ok(());
        }
        let mut found = 0_u64;
        let compared = self.arrays.visit(area, |&(_, formula)| {
            found += 1;
            visit(formula);
        });
        match budget {
            Some(budget) => budget.charge_dependency_edges(found + compared / 64),
            None => Ok(()),
        }
    }
}

/// The cells of one reference that a formula reads, on the named sheet or on
/// the sheet of the formula.
#[derive(Clone, Copy)]
enum Precedent<'e> {
    Cell(Option<&'e str>, u32, u32),
    Range(Option<&'e str>, CellArea),
    /// The cells among which the values of other cells select those that the
    /// formula reads.
    Selection(Option<&'e str>, CellArea),
}

/// Calls `visit` with every reference that `expr` reads, from left to right,
/// whichever branches the evaluation takes. The cells are those that the
/// functions read, as [`push_argument_reads`] tells.
///
/// `stack` is scratch space, empty on entry and after success.
///
/// [`push_argument_reads`]: functions::reads::push_argument_reads
fn visit_precedents<'e>(
    expr: &'e Expr,
    stack: &mut Vec<ArgumentRead<'e>>,
    mut visit: impl FnMut(Precedent<'e>) -> Result<()>,
) -> Result<()> {
    stack.push(ArgumentRead::Value(expr));
    while let Some(next) = stack.pop() {
        let expr = match next {
            ArgumentRead::Value(expr) => expr,
            ArgumentRead::Cells {
                origin,
                area,
                certain,
            } => {
                let sheet = origin.sheet.as_deref();
                visit(if certain {
                    Precedent::Range(sheet, area)
                } else {
                    Precedent::Selection(sheet, area)
                })?;
                continue;
            }
        };
        match expr {
            Expr::CellRef(cell) => {
                if let Ok(col) = column_name_to_number(&cell.col) {
                    visit(Precedent::Cell(cell.sheet.as_deref(), col, cell.row))?;
                }
            }
            Expr::Range { start, end } => {
                if let Some(area) = range_area(start, end) {
                    visit(Precedent::Range(start.sheet.as_deref(), area))?;
                }
            }
            Expr::SheetSpan(span) => {
                if let Some(area) = range_area(&span.start, &span.end) {
                    for sheet in span.sheets().unwrap_or_default() {
                        visit(Precedent::Range(Some(sheet), area))?;
                    }
                }
            }
            Expr::Function { name, args } => {
                functions::reads::push_argument_reads(name, args, stack);
            }
            Expr::ReferenceOp { op, left, right } => {
                functions::reads::push_reference_reads(*op, left, right, stack);
            }
            Expr::BinaryOp { left, right, .. } => {
                stack.push(ArgumentRead::Value(right));
                stack.push(ArgumentRead::Value(left));
            }
            Expr::UnaryOp { operand, .. } | Expr::Paren(operand) | Expr::NameValue(operand) => {
                stack.push(ArgumentRead::Value(operand));
            }
            Expr::Call { callee, args } => {
                stack.extend(args.iter().rev().map(ArgumentRead::Value));
                stack.push(ArgumentRead::Value(callee));
            }
            _ => {}
        }
    }
    Ok(())
}

/// Which formula cells a formula has to follow.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Follow {
    /// Every one that it may read.
    Possible,
    /// Those that it names. It reads the cells of a [`Precedent::Selection`]
    /// whether they are calculated or not.
    Certain,
}

/// Call `visit` with the index of every formula cell that `expr` has to
/// follow, and return whether it holds a [`Precedent::Selection`].
///
/// When `budget` is set, dependency work is charged before it is done: one
/// unit per single-cell reference and per range, plus one per formula column
/// a range covers and one per formula cell inside it. Ranges over cells
/// without formulas therefore cost the same as a single reference.
///
/// `current_index` is the entry of `index` for the sheet of the formula.
fn visit_formula_dependencies<'e>(
    expr: &'e Expr,
    stack: &mut Vec<ArgumentRead<'e>>,
    follow: Follow,
    current_index: Option<&SheetFormulaIndex>,
    index: &HashMap<&str, SheetFormulaIndex>,
    budget: Option<&FormulaBudget>,
    mut visit: impl FnMut(u32),
) -> Result<bool> {
    let sheet_index = |sheet: Option<&str>| match sheet {
        Some(sheet) => index.get(sheet),
        None => current_index,
    };
    let mut selects = false;
    visit_precedents(expr, stack, |precedent| {
        if matches!(precedent, Precedent::Selection(..)) {
            selects = true;
            if follow == Follow::Certain {
                return Ok(());
            }
        }
        if let Some(budget) = budget {
            budget.charge_dependency_edges(1)?;
        }
        match precedent {
            Precedent::Cell(sheet, col, row) => {
                let Some(sheet_index) = sheet_index(sheet) else {
                    return Ok(());
                };
                if let Some(found) = sheet_index.find(col, row) {
                    visit(found);
                } else {
                    let cell = CellArea {
                        min_col: col,
                        min_row: row,
                        max_col: col,
                        max_row: row,
                    };
                    sheet_index.visit_arrays(cell, budget, &mut visit)?;
                }
            }
            Precedent::Range(sheet, area) | Precedent::Selection(sheet, area) => {
                let Some(sheet_index) = sheet_index(sheet) else {
                    return Ok(());
                };
                let first = sheet_index
                    .columns
                    .partition_point(|&(col, _, _)| col < area.min_col);
                for &(col, from, to) in &sheet_index.columns[first..] {
                    if col > area.max_col {
                        break;
                    }
                    let cells = &sheet_index.cells[from..to];
                    let low = cells.partition_point(|&(_, row, _)| row < area.min_row);
                    let high = cells.partition_point(|&(_, row, _)| row <= area.max_row);
                    if let Some(budget) = budget {
                        let found = u64::try_from(high - low).unwrap_or(u64::MAX);
                        budget.charge_dependency_edges(found.saturating_add(1))?;
                    }
                    for &(_, _, found) in &cells[low..high] {
                        visit(found);
                    }
                }
                sheet_index.visit_arrays(area, budget, &mut visit)?;
            }
        }
        Ok(())
    })?;
    Ok(selects)
}

/// Order workbook formula cells so that each one follows every formula cell
/// it references, and return indices into `formula_cells`.
///
/// Unlike [`build_dependency_graph`], only edges between formula cells are
/// stored (four bytes each), so a range over plain values adds no edges
/// whatever its size. Dependency work is charged as described on
/// [`FormulaLimits::operation_dependency_edges`](crate::formula::FormulaLimits::operation_dependency_edges),
/// and each push to and pop from the ready queue as one queue operation.
/// Formulas ready at the same time come out by `(sheet name, row, column)`.
///
/// A formula follows every cell among which an INDEX call selects during the
/// calculation. Where that alone makes a cycle, the formulas without a place in
/// the order follow the cells that they name, those with such a call as late as
/// possible: when one reads a cell before its turn, the evaluator calculates
/// that cell, or finds the cycle if there is one. Any other cycle and duplicate
/// coordinates return [`Error::CircularReference`].
///
/// `filled_area` gives the cells of the formula at an index when it is an array
/// formula over several cells. No two of these areas share a cell. Every formula that
/// reads one of the cells follows the array formula.
pub(crate) fn order_formula_cells(
    formula_cells: &[(CellCoord, Expr)],
    filled_area: impl Fn(usize) -> Option<CellArea>,
    budget: &FormulaBudget,
) -> Result<Vec<usize>> {
    let count = formula_cells.len();
    let cell = |idx: usize| &formula_cells[idx];
    let (mut order, selecting) = order_cells(count, cell, &filled_area, Follow::Possible, budget)?;
    if order.len() == count {
        return Ok(order);
    }

    let mut is_ordered: Vec<bool> = Vec::new();
    is_ordered
        .try_reserve_exact(count)
        .map_err(|_| ordering_allocation_error())?;
    is_ordered.resize(count, false);
    for &idx in &order {
        is_ordered[idx] = true;
    }
    // Without a selection among the rest, the cycle is certain.
    if selecting.iter().all(|&idx| is_ordered[idx]) {
        return Err(ordering_cycle());
    }
    let mut rest: Vec<usize> = Vec::new();
    rest.try_reserve_exact(count - order.len())
        .map_err(|_| ordering_allocation_error())?;
    rest.extend((0..count).filter(|&idx| !is_ordered[idx]));
    let cell = |position: usize| &formula_cells[rest[position]];
    let filled_area = |position: usize| filled_area(rest[position]);
    let (tail, _) = order_cells(rest.len(), cell, filled_area, Follow::Certain, budget)?;
    if tail.len() != rest.len() {
        return Err(ordering_cycle());
    }
    order.extend(tail.into_iter().map(|position| rest[position]));
    Ok(order)
}

fn ordering_cycle() -> Error {
    Error::CircularReference {
        cell: "multiple cells".to_string(),
    }
}

/// Calls `visit` for every one of `formula_cells`, given by index, that may read a cell of
/// `areas`, the areas of each sheet by its name, with the value of that area. `None`
/// stands for every area: the cells that OFFSET reads are found when it runs.
pub(crate) fn visit_readers(
    formula_cells: &[(CellCoord, Expr)],
    areas: &HashMap<&str, FilledCells<usize>>,
    budget: &FormulaBudget,
    mut visit: impl FnMut(usize, Option<usize>),
) -> Result<()> {
    let mut stack = Vec::new();
    for (idx, (coord, expr)) in formula_cells.iter().enumerate() {
        if may_read_other_cells(expr) {
            visit(idx, None);
            continue;
        }
        visit_precedents(expr, &mut stack, |precedent| {
            let (sheet, area) = match precedent {
                Precedent::Cell(sheet, col, row) => {
                    let cell = CellArea {
                        min_col: col,
                        min_row: row,
                        max_col: col,
                        max_row: row,
                    };
                    (sheet, cell)
                }
                Precedent::Range(sheet, area) | Precedent::Selection(sheet, area) => (sheet, area),
            };
            let Some(areas) = areas.get(sheet.unwrap_or(&coord.sheet)) else {
                return Ok(());
            };
            let compared = areas.visit(area, |&(_, value)| visit(idx, Some(value)));
            budget.charge_dependency_edges(1 + compared / 64)
        })?;
    }
    Ok(())
}

/// One run of [`order_formula_cells`] over the `count` formula cells that
/// `formula_cell` returns by position. Returns the positions of the cells that
/// have a place in the order, and those of all formulas that hold a
/// [`Precedent::Selection`]. Cells on and behind a cycle have no place.
fn order_cells<'c>(
    count: usize,
    formula_cell: impl Fn(usize) -> &'c (CellCoord, Expr),
    filled_area: impl Fn(usize) -> Option<CellArea>,
    follow: Follow,
    budget: &FormulaBudget,
) -> Result<(Vec<usize>, Vec<usize>)> {
    let formula_cells = || (0..count).map(&formula_cell).enumerate();

    /// The formula cells of a sheet, and the array formulas over several cells.
    type Formulas = (Vec<(u32, u32, u32)>, Vec<(CellArea, u32)>);

    let mut by_sheet: HashMap<&str, Formulas> = HashMap::new();
    for (idx, (coord, _)) in formula_cells() {
        let filled = filled_area(idx);
        let idx = u32::try_from(idx)
            .map_err(|_| Error::Internal("too many formula cells to order".to_string()))?;
        let (cells, arrays) = by_sheet.entry(coord.sheet.as_str()).or_default();
        if let Some(area) = filled {
            arrays
                .try_reserve(1)
                .map_err(|_| ordering_allocation_error())?;
            arrays.push((area, idx));
            continue;
        }
        cells
            .try_reserve(1)
            .map_err(|_| ordering_allocation_error())?;
        cells.push((coord.col, coord.row, idx));
    }
    let mut index: HashMap<&str, SheetFormulaIndex> = HashMap::new();
    index
        .try_reserve(by_sheet.len())
        .map_err(|_| ordering_allocation_error())?;
    for (sheet, (mut cells, arrays)) in by_sheet {
        cells.sort_unstable();
        if cells
            .windows(2)
            .any(|pair| (pair[0].0, pair[0].1) == (pair[1].0, pair[1].1))
        {
            return Err(ordering_cycle());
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
        let sheet_index = SheetFormulaIndex {
            cells,
            columns,
            arrays: FilledCells::new(arrays),
        };
        index.insert(sheet, sheet_index);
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
    let mut stack = Vec::new();
    // The formulas that skip a selection, when they have to come late.
    let mut is_late: Vec<bool> = Vec::new();
    if follow == Follow::Certain {
        is_late
            .try_reserve_exact(count)
            .map_err(|_| ordering_allocation_error())?;
    }
    let mut selecting: Vec<usize> = Vec::new();
    // The formulas of a sheet are listed together, so its index is looked up
    // once.
    let mut sheet = "";
    let mut sheet_index = None;
    for (idx, (coord, expr)) in formula_cells() {
        let mut found = 0usize;
        if idx == 0 || coord.sheet != sheet {
            sheet = &coord.sheet;
            sheet_index = index.get(sheet);
        }
        let visit = |dependency| {
            offsets[dependency as usize + 1] += 1;
            found += 1;
        };
        let selects = visit_formula_dependencies(
            expr,
            &mut stack,
            follow,
            sheet_index,
            &index,
            Some(budget),
            visit,
        )?;
        if selects {
            selecting
                .try_reserve(1)
                .map_err(|_| ordering_allocation_error())?;
            selecting.push(idx);
        }
        if follow == Follow::Certain {
            is_late.push(selects);
        }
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
    for (idx, (coord, expr)) in formula_cells() {
        // The first pass found no reference to a formula cell.
        if in_degree[idx] == 0 {
            continue;
        }
        if coord.sheet != sheet {
            sheet = &coord.sheet;
            sheet_index = index.get(sheet);
        }
        let dependent = idx as u32;
        let visit = |dependency| {
            let slot = &mut cursor[dependency as usize];
            dependents[*slot] = dependent;
            *slot += 1;
        };
        visit_formula_dependencies(expr, &mut stack, follow, sheet_index, &index, None, visit)?;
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
        let key = |idx: u32| {
            let coord = &formula_cell(idx as usize).0;
            (coord.sheet.as_str(), coord.row, coord.col)
        };
        let late = |idx: u32| is_late.get(idx as usize);
        late(a).cmp(&late(b)).then_with(|| key(a).cmp(&key(b)))
    });
    let mut rank: Vec<u32> = Vec::new();
    rank.try_reserve_exact(count)
        .map_err(|_| ordering_allocation_error())?;
    rank.resize(count, 0);
    for (position, &idx) in by_rank.iter().enumerate() {
        rank[idx as usize] = position as u32;
    }

    // Kahn's algorithm.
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
    Ok((sorted, selecting))
}

/// Build a dependency graph from formula cells.
/// Returns a map from each formula cell to the cells it depends on.
///
/// Not used by SheetKit itself; planned for removal in 2.0.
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
///
/// Not used by SheetKit itself; planned for removal in 2.0.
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
    visit_precedents(expr, &mut Vec::new(), |precedent| {
        let (sheet, area) = match precedent {
            Precedent::Cell(sheet, col, row) => {
                let area = CellArea {
                    min_col: col,
                    min_row: row,
                    max_col: col,
                    max_row: row,
                };
                (sheet, area)
            }
            Precedent::Range(sheet, area) | Precedent::Selection(sheet, area) => (sheet, area),
        };
        let sheet = sheet.unwrap_or(current_sheet);
        budget.charge_dependency_edges(area.len())?;
        let count = usize::try_from(area.len())
            .map_err(|_| Error::Internal("formula graph capacity overflow".to_string()))?;
        refs.try_reserve(count)
            .map_err(|_| Error::Internal("formula graph allocation failed".to_string()))?;
        for row in area.min_row..=area.max_row {
            for col in area.min_col..=area.max_col {
                refs.push(CellCoord {
                    sheet: sheet.to_string(),
                    col,
                    row,
                });
            }
        }
        Ok(())
    })?;
    Ok(refs)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::formula::ast::{BinaryOperator, CellReference, Expr, UnaryOperator};
    use crate::formula::budget::{FormulaBudget, FormulaLimits};
    use crate::formula::parser::parse_formula;

    /// [`super::order_formula_cells`] for formulas that fill one cell each.
    fn order_formula_cells(
        formula_cells: &[(CellCoord, Expr)],
        budget: &FormulaBudget,
    ) -> Result<Vec<usize>> {
        super::order_formula_cells(formula_cells, |_| None, budget)
    }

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
    fn equal_texts_are_equal_in_lowercase() {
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
                    )
                    .is_eq(),
                    left.to_lowercase() == right.to_lowercase(),
                    "{left:?} vs {right:?}"
                );
            }
        }
    }

    #[test]
    fn long_equal_texts_are_equal_in_lowercase() {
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
                let (first, second) = (CellValue::String(a.clone()), CellValue::String(b.clone()));
                let order = compare_values(&first, &second);
                assert_eq!(order, compare_values(&second, &first).reverse());
                assert_eq!(
                    order.is_eq(),
                    a.to_lowercase() == b.to_lowercase(),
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

    fn queue_limits(operations: u64) -> FormulaBudget {
        FormulaBudget::for_calculation(FormulaLimits {
            operation_ready_queue_ops: operations,
            ..FormulaLimits::secure_default()
        })
        .unwrap()
    }

    #[test]
    fn ready_queue_budget_is_cumulative_and_deterministic() {
        let cells = parsed_formula_cells(&[(2, 1, "1"), (1, 1, "2")]);
        assert_eq!(
            order_formula_cells(&cells, &queue_limits(4)).unwrap(),
            [1, 0]
        );
        let error = order_formula_cells(&cells, &queue_limits(3)).unwrap_err();
        assert_eq!(
            error.resource_metadata().unwrap().dimension_code(),
            "operation_count"
        );
    }

    #[test]
    fn large_independent_graph_has_exact_bounded_queue_work() {
        let cells: Vec<(u32, u32, &str)> = (1..=1_024).rev().map(|row| (1, row, "1")).collect();
        let cells = parsed_formula_cells(&cells);
        let order = order_formula_cells(&cells, &queue_limits(2_048)).unwrap();
        assert!(order.into_iter().eq((0..1_024).rev()));

        let error = order_formula_cells(&cells, &queue_limits(2_047)).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!((metadata.limit(), metadata.observed()), (2_047, 2_048));
    }

    /// The order that [`order_formula_cells`] must give, from the full graph:
    /// repeatedly the first cell by (sheet, row, column) whose formula
    /// dependencies all come before it.
    fn reference_order(
        cells: &[CellCoord],
        deps: &HashMap<CellCoord, Vec<CellCoord>>,
    ) -> Vec<CellCoord> {
        let mut sorted: Vec<CellCoord> = Vec::new();
        while sorted.len() < cells.len() {
            let next = cells
                .iter()
                .filter(|cell| !sorted.contains(cell))
                .filter(|cell| {
                    deps[*cell]
                        .iter()
                        .all(|dep| !cells.contains(dep) || sorted.contains(dep))
                })
                .min_by_key(|cell| (&cell.sheet, cell.row, cell.col))
                .expect("the graph should have no cycle");
            sorted.push(next.clone());
        }
        sorted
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
        let expected = reference_order(&coords, &graph);
        let actual: Vec<CellCoord> = order.iter().map(|&idx| coords[idx].clone()).collect();
        assert_eq!(actual, expected);
    }

    #[test]
    fn formula_order_resolves_references_on_the_sheet_of_each_formula() {
        // The sheets alternate, so the lookup has to follow every formula.
        let mut cells = parsed_formula_cells(&[
            (1, 1, "B1+1"),
            (1, 1, "B1+1"),
            (2, 1, "Sheet2!A1"),
            (2, 1, "7"),
        ]);
        for idx in [1, 3] {
            cells[idx].0.sheet = "Sheet2".to_string();
        }
        let order = order_formula_cells(&cells, &FormulaBudget::secure_calculation()).unwrap();
        assert_eq!(order, [3, 1, 2, 0]);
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
    fn formulas_with_a_selection_on_a_cycle_come_as_late_as_possible() {
        // A1 and B1 are among the cells that INDEX selects from, so nothing can
        // be first. B2 has to follow A1 but not B1.
        let cells = parsed_formula_cells(&[
            (1, 1, "SUM(INDEX(A1:B9,C1))"),
            (2, 1, "SUM(INDEX(A1:B9,C2))+C3"),
            (2, 2, "A1*2"),
            (3, 3, "1"),
        ]);
        // Two operations for each formula, as in an order without a cycle.
        let order = order_formula_cells(&cells, &queue_limits(8)).unwrap();
        assert_eq!(order, [3, 0, 2, 1]);
        assert!(order_formula_cells(&cells, &queue_limits(7)).is_err());

        // The numbers of INDEX are certain.
        let cells = parsed_formula_cells(&[(1, 1, "SUM(INDEX(A1:B9,B1))"), (2, 1, "A1")]);
        let result = order_formula_cells(&cells, &FormulaBudget::secure_calculation());
        assert!(matches!(result, Err(Error::CircularReference { .. })));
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

    fn eval_numbers(op: BinaryOperator, left: f64, right: f64) -> CellValue {
        let expr = Expr::BinaryOp {
            op,
            left: Box::new(Expr::Number(left)),
            right: Box::new(Expr::Number(right)),
        };
        evaluate(&expr, &make_snapshot()).unwrap()
    }

    #[test]
    fn arithmetic_operators() {
        for (op, left, right, expected) in [
            (BinaryOperator::Add, 10.0, 5.0, 15.0),
            (BinaryOperator::Sub, 10.0, 3.0, 7.0),
            (BinaryOperator::Mul, 4.0, 5.0, 20.0),
            (BinaryOperator::Div, 20.0, 4.0, 5.0),
            (BinaryOperator::Pow, 2.0, 10.0, 1024.0),
        ] {
            assert_eq!(
                eval_numbers(op, left, right),
                CellValue::Number(expected),
                "{op:?}"
            );
        }
    }

    #[test]
    fn comparison_operators() {
        // Results for a smaller, an equal, and a larger left operand.
        for (op, expected) in [
            (BinaryOperator::Eq, [false, true, false]),
            (BinaryOperator::Ne, [true, false, true]),
            (BinaryOperator::Lt, [true, false, false]),
            (BinaryOperator::Le, [true, true, false]),
            (BinaryOperator::Gt, [false, false, true]),
            (BinaryOperator::Ge, [false, true, true]),
        ] {
            for (left, expected) in [3.0, 5.0, 7.0].into_iter().zip(expected) {
                assert_eq!(
                    eval_numbers(op, left, 5.0),
                    CellValue::Bool(expected),
                    "{left} {op:?} 5"
                );
            }
        }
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

        assert_eq!(
            evaluate(&expr, &snap).unwrap(),
            CellValue::Error("#DIV/0!".to_string())
        );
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
        // B1 = B2, ..., B4 = B1: a cycle of four links.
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
            snap.set_cell(
                "Sheet1",
                2,
                row,
                CellValue::Formula {
                    expr: format!("B{}", row % 4 + 1),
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
        let limit = nesting(5);
        let mut evaluator = Evaluator::new(&snap).with_native_recursion_limit(limit);
        let value = evaluator.eval_expr(&nested(5)).unwrap();
        assert_eq!(value, CellValue::Number(1.0));
        let error = evaluator.eval_expr(&nested(6)).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.operation_code(), "formula_calculate");
        assert_eq!(metadata.dimension_code(), "nesting_depth");
        assert_eq!(metadata.stage_code(), Some("calculate"));
        assert_eq!(
            (metadata.limit(), metadata.observed()),
            (limit, limit + FUNCTION_FRAME_WEIGHT)
        );
        // The failed evaluation released its frames, cells, and context.
        assert_eq!(evaluator.eval_expr(&nested(5)).unwrap(), value);
        assert_eq!(evaluator.native_depth, 0);
        assert!(evaluator.eval_stack.is_empty() && evaluator.cell_contexts.is_empty());

        // Referenced formulas do not add up: with room for two links, a
        // chain of four still evaluates and a cycle of four is still found.
        let mut evaluator = Evaluator::new(&snap).with_native_recursion_limit(chain(2));
        let first = parse_formula("A1").unwrap();
        for _ in 0..2 {
            assert_eq!(evaluator.eval_expr(&first).unwrap(), CellValue::Number(7.0));
            assert!(matches!(
                evaluator.eval_expr(&parse_formula("B1").unwrap()),
                Err(Error::CircularReference { .. })
            ));
            assert_eq!(evaluator.native_depth, 0);
            assert!(evaluator.eval_stack.is_empty() && evaluator.cell_contexts.is_empty());
        }

        // Without room for one referenced formula, the evaluation fails.
        let one_cell = CELL_REFERENCE_FRAME_WEIGHT + EXPR_FRAME_WEIGHT;
        let mut evaluator = Evaluator::new(&snap).with_native_recursion_limit(one_cell - 1);
        let error = evaluator.eval_expr(&first).unwrap_err();
        assert_eq!(error.resource_metadata().unwrap().observed(), one_cell);
    }

    #[test]
    fn number_text_shortcuts_match_the_general_format() {
        let mut state = 0x9e37_79b9_7f4a_7c15_u64;
        for case in 0..20_000 {
            state ^= state << 13;
            state ^= state >> 7;
            state ^= state << 17;
            // Up to 19 digits around every threshold, and arbitrary numbers.
            let scaled = (state >> (case % 60)) as f64 / 10_f64.powi(case % 27);
            for number in [scaled, -scaled, f64::from_bits(state)] {
                if number.is_finite() {
                    assert_eq!(number_text(number), general_text(number), "{number:e}");
                }
            }
        }
    }

    #[test]
    fn text_folds_unicode_case_one_character_at_a_time() {
        let same = [
            ("\u{c9}", "\u{e9}"),
            ("\u{39f}\u{3a3}", "\u{3bf}\u{3c2}"),
            ("\u{3c3}", "\u{3c2}"),
            ("\u{1e9e}", "\u{df}"),
            ("\u{17f}", "S"),
            ("\u{b5}", "\u{3bc}"),
            ("\u{212a}elvin", "KELVIN"),
            ("prefix12\u{416}", "PREFIX12\u{436}"),
            ("ss", "\u{df}"),
            ("Stra\u{df}e", "STRASSE"),
            ("s\u{df}", "\u{df}s"),
            ("\u{fb03}", "FFI"),
            ("\u{ff21}\u{ff11}\u{3000}\u{ff5e}", "a1 ~"),
            ("ガギグ", "ｶﾞｷﾞｸﾞ"),
            ("ヂヅデド", "ﾁﾞﾂﾞﾃﾞﾄﾞ"),
            ("バパビピボポ", "ﾊﾞﾊﾟﾋﾞﾋﾟﾎﾞﾎﾟ"),
            ("ヴー・。「ン」、ッ", "ｳﾞｰ･｡｢ﾝ｣､ｯ"),
            ("がゔぱぁ", "ガヴパア"),
            ("ツテトナハホマ", "ﾂﾃﾄﾅﾊﾎﾏ"),
            ("ァィゥェォッャュョヮヵヶ", "ｱｲｳｴｵﾂﾔﾕﾖﾜｶｹ"),
            ("ｧｨｩｪｫｯｬｭｮ", "ぁぃぅぇぉっゃゅょ"),
            (
                "\u{31f0}\u{31f1}\u{31f2}\u{31f3}\u{31f4}\u{31f5}",
                "クシストヌハ",
            ),
            (
                "\u{31f6}\u{31f7}\u{31f8}\u{31f9}\u{31fa}\u{31fb}",
                "ヒフヘホムラ",
            ),
            ("\u{31fc}\u{31fd}\u{31fe}\u{31ff}", "リルレロ"),
            ("￠￡￢￣￤￥￦", "¢£¬¯¦¥₩"),
        ];
        for (a, b) in same {
            assert_eq!(compare_text(a, b), Ordering::Equal, "{a:?} {b:?}");
            assert_eq!(compare_text(b, a), Ordering::Equal, "{b:?} {a:?}");
        }
        for (a, b) in [
            ("i", "\u{131}"),
            ("i\u{307}", "\u{130}"),
            ("s", "\u{df}"),
            ("ae", "\u{e6}"),
            ("カ", "ガ"),
            ("ハ", "バ"),
            ("バ", "パ"),
            ("ヽ", "ゝ"),
            ("ッ", "チ"),
            ("prefix12\u{436}", "PREFIX12\u{417}\u{416}"),
        ] {
            assert_ne!(compare_text(a, b), Ordering::Equal, "{a:?} {b:?}");
            assert_eq!(compare_text(a, b), compare_text(b, a).reverse());
        }
    }

    #[test]
    fn accents_and_voice_marks_sort_after_the_base_letters() {
        let sorted = [
            "e", "\u{e9}", "ea", "\u{e9}a", "eb", "f", "\u{17a}", "カア", "ガア", "カイ", "ガイ",
            "\u{4e2d}",
        ];
        for (at, a) in sorted.iter().enumerate() {
            for (other, b) in sorted.iter().enumerate() {
                assert_eq!(compare_text(a, b), at.cmp(&other), "{a:?} {b:?}");
            }
        }
    }

    #[test]
    fn rich_text_compares_as_its_plain_text() {
        let rich = |text: &str| {
            CellValue::RichString(vec![crate::rich_text::RichTextRun {
                text: text.to_string(),
                font: None,
                size: None,
                bold: false,
                italic: false,
                color: None,
            }])
        };
        let plain = CellValue::String("b".to_string());
        assert_eq!(compare_values(&rich("B"), &plain), Ordering::Equal);
        assert_eq!(compare_values(&rich("a"), &plain), Ordering::Less);
        assert_eq!(compare_values(&rich("a"), &rich("b")), Ordering::Less);
        assert_eq!(
            compare_values(&rich(""), &CellValue::Empty),
            Ordering::Equal
        );
    }

    #[test]
    fn failures_map_to_cell_errors_or_abort() {
        for (error, code) in [
            (Error::FormulaError("#N/A".to_string()), Some("#N/A")),
            (Error::FormulaError("bad text".to_string()), Some("#VALUE!")),
            (
                Error::UnknownFunction {
                    name: "F".to_string(),
                },
                Some("#NAME?"),
            ),
            (Error::InvalidColumnNumber(20_000), Some("#REF!")),
            (Error::InvalidRowNumber(0), Some("#REF!")),
            (Error::Internal("empty formula".to_string()), None),
            (
                Error::CircularReference {
                    cell: "A1".to_string(),
                },
                None,
            ),
        ] {
            assert_eq!(cell_error_code(&error), code, "{error}");
        }
    }

    #[test]
    fn unsupported_formulas_are_classified() {
        for formula in [
            "SUM(A1:A3)+IFERROR(B1,-2%)",
            "_xlfn.IFS(A1,1)",
            "#N/A",
            "IFERROR(#NAME?,A1)",
            "Sheet2!XFD1048576",
            "MATCH(1,A1,0)",
            "VLOOKUP(1,A1,1)+HLOOKUP(1,Sheet2!A1,1)",
            "LOOKUP(1,A1:A3,B1)",
            "INDEX(A1,1)",
        ] {
            let expr = parse_formula(formula).unwrap();
            assert_eq!(
                scalar_support(&expr, false, Unknown::Reject),
                Ok(Cells::Direct),
                "{formula}"
            );
        }
        for (formula, reason) in [
            ("1+(-SUM(_xlfn.WEBSERVICE(A1)))", "unknown function"),
            ("SUM(1,Rate,#NAME?)", "defined name"),
            ("COUNTIF(Sheet1!Rate1,1)", "defined name"),
            ("MATCH(1,A1+0,0)", "array evaluation"),
            ("LOOKUP(1,A1:A3,IF(A1,B1))", "array evaluation"),
            ("IRR(A1:A3+B1)", "array evaluation"),
        ] {
            let expr = parse_formula(formula).unwrap();
            assert_eq!(
                scalar_support(&expr, false, Unknown::Reject),
                Err(reason),
                "{formula}"
            );
        }
        let outside = |col: &str, row| {
            Expr::CellRef(CellReference {
                col: col.to_string(),
                row,
                abs_col: false,
                abs_row: false,
                sheet: None,
            })
        };
        for expr in [outside("RATE", 1), outside("A", 0), outside("A", 1_048_577)] {
            assert_eq!(
                scalar_support(&expr, false, Unknown::Reject),
                Err("defined name or reference outside the grid")
            );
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
        assert_eq!(
            evaluate(&expr, &snap).unwrap(),
            CellValue::Error("#NAME?".to_string())
        );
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
        assert_eq!(
            evaluate(&expr, &snap).unwrap(),
            CellValue::Error("#VALUE!".to_string())
        );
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
