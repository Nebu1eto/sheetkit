//! The values that exist inside a formula besides the ones a cell can hold:
//! arrays and references.

use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::Arc;

use crate::cell::CellValue;
use crate::error::{Error, Result};
use crate::formula::ast::{
    ArrayConstant, BinaryOperator, CellReference, Expr, ReferenceOperator, ReleaseOnDrop,
    SheetSpan, UnaryOperator,
};
use crate::formula::eval::{
    blank_as_zero, coerce_to_string, error_into_value, finite_number, function_value, is_sum,
    normalize_zero, range_allocation_error, range_area, spans_sheets, text_bytes,
    uncalculated_error, CellArea, Evaluator, OccupiedCells, Unknown, CELL_VALUE_SLOT_BYTES,
    RANGE_CELL_FRAME_WEIGHT,
};
use crate::formula::functions::lambda::{self, LambdaValue};
use crate::formula::functions::lookup::area_range;
use crate::formula::functions::reads::unwrapped;
use crate::formula::functions::reference::{referred, Referred};
use crate::formula::functions::{self, ArrayBody, Builtin, Parameter, Unions};
use crate::utils::cell_ref::column_name_to_number;
use crate::utils::constants::MAX_ROWS;

/// The most elements of one array.
pub(crate) const MAX_ARRAY_ELEMENTS: u64 = 1 << 21;
/// The most elements that the arrays of one calculation hold at a time.
pub(crate) const MAX_LIVE_ELEMENTS: u64 = 1 << 22;
/// The most elements that a function goes through in one array, those of
/// repeated rows included.
const MAX_WALKED_ELEMENTS: u64 = 1 << 26;
/// The most areas of one reference.
pub(crate) const MAX_REFERENCE_AREAS: u64 = 1 << 14;

/// What a part of a formula gives.
#[derive(Clone)]
pub(crate) enum Value {
    /// A value that a cell can hold; never a formula or rich text.
    Scalar(CellValue),
    Array(ArrayValue),
    /// Cells that nothing has read yet.
    Reference(Reference),
    /// A function that LAMBDA made. No cell and no array can hold it.
    Lambda(LambdaValue),
}

impl Value {
    /// The error value `code`.
    pub(crate) fn error(code: &str) -> Self {
        Self::Scalar(CellValue::Error(code.to_string()))
    }
}

/// How a part of a formula reads a reference where a value is expected.
/// Arrays spread over the operators and functions around them in every mode.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Mode {
    /// An ordinary formula: a range gives the cell in the row or column of the
    /// formula (implicit intersection).
    Cell,
    /// The argument of a parameter that takes arrays, in an ordinary formula:
    /// a range gives the array of its cells.
    Argument,
    /// An array formula in one cell: a range gives the array of its cells
    /// everywhere.
    Formula,
    /// An array formula that fills several cells. Functions such as VLOOKUP
    /// then also use every element of an array of lookup values.
    Cells,
}

impl Mode {
    /// The mode of the argument of a parameter that takes arrays.
    pub(crate) fn of_array(self) -> Self {
        match self {
            Self::Cell => Self::Argument,
            mode => mode,
        }
    }

    /// The mode of the arguments of functions such as IF, which end the
    /// effect of a parameter that takes arrays.
    pub(crate) fn of_branch(self) -> Self {
        match self {
            Self::Argument => Self::Cell,
            mode => mode,
        }
    }
}

/// Counts the elements of an array as alive until it is dropped.
#[derive(Debug)]
pub(crate) struct Lease {
    live: Arc<AtomicU64>,
    count: u64,
}

impl Clone for Lease {
    fn clone(&self) -> Self {
        self.live.fetch_add(self.count, Ordering::Relaxed);
        Self {
            live: self.live.clone(),
            count: self.count,
        }
    }
}

impl Drop for Lease {
    fn drop(&mut self) {
        self.live.fetch_sub(self.count, Ordering::Relaxed);
    }
}

/// A rectangle of values with at least one row and column.
///
/// The last row that is stored stands for all rows after it as well. That way
/// the array of a whole column holds the used rows and one blank row.
///
/// Clones share the elements until one of them is changed.
#[derive(Debug, Clone)]
pub(crate) struct ArrayValue {
    rows: usize,
    columns: usize,
    elements: Arc<Elements>,
}

#[derive(Debug, Clone)]
struct Elements {
    /// Whole rows, at least one and at most as many as the array has.
    values: Vec<CellValue>,
    lease: Option<Lease>,
}

impl PartialEq for ArrayValue {
    fn eq(&self, other: &Self) -> bool {
        (self.rows, self.columns, self.values()) == (other.rows, other.columns, other.values())
    }
}

impl ArrayValue {
    /// The array of `rows` rows with `values`, whose last row repeats, or
    /// `None` when they are not whole rows, none, or too many.
    pub(crate) fn new(rows: usize, columns: usize, values: Vec<CellValue>) -> Option<Self> {
        let is_whole = columns > 0 && !values.is_empty() && values.len().is_multiple_of(columns);
        (is_whole && values.len() / columns <= rows).then_some(Self {
            rows,
            columns,
            elements: Arc::new(Elements {
                values,
                lease: None,
            }),
        })
    }

    /// Counts the stored elements in `live` as long as the array exists.
    pub(crate) fn leased(mut self, live: &Arc<AtomicU64>) -> Self {
        let elements = Arc::make_mut(&mut self.elements);
        let count = elements.values.len() as u64;
        live.fetch_add(count, Ordering::Relaxed);
        elements.lease = Some(Lease {
            live: live.clone(),
            count,
        });
        self
    }

    pub(crate) fn rows(&self) -> usize {
        self.rows
    }

    pub(crate) fn columns(&self) -> usize {
        self.columns
    }

    /// The number of rows that are stored; the last one repeats.
    pub(crate) fn stored_rows(&self) -> usize {
        self.values().len() / self.columns
    }

    /// The stored values, row by row.
    pub(crate) fn values(&self) -> &[CellValue] {
        &self.elements.values
    }

    /// The stored values to change, copied first when another array shares them.
    /// A loop should ask for them once.
    pub(crate) fn values_mut(&mut self) -> &mut [CellValue] {
        &mut Arc::make_mut(&mut self.elements).values
    }

    /// The value at the 0-based `row` and `column`, which must exist.
    pub(crate) fn get(&self, row: usize, column: usize) -> &CellValue {
        &self.values()[row.min(self.stored_rows() - 1) * self.columns + column]
    }

    /// The first `rows` rows and `columns` columns, at least one of each, or all
    /// that there are. Frees the memory of the rest.
    fn cut(mut self, rows: usize, columns: usize) -> Self {
        let kept_columns = self.columns.min(columns).max(1);
        let kept_rows = self.rows.min(rows).max(1);
        if (kept_rows, kept_columns) == (self.rows, self.columns) {
            return self;
        }
        let stored_rows = self.stored_rows().min(kept_rows);
        let elements = Arc::make_mut(&mut self.elements);
        elements.values.truncate(stored_rows * self.columns);
        let mut position = 0;
        elements.values.retain(|_| {
            let is_kept = position % self.columns < kept_columns;
            position += 1;
            is_kept
        });
        elements.values.shrink_to_fit();
        (self.rows, self.columns) = (kept_rows, kept_columns);
        match elements.lease.take() {
            Some(lease) => self.leased(&lease.live),
            None => self,
        }
    }

    /// The top-left value.
    pub(crate) fn into_first(self) -> CellValue {
        match Arc::try_unwrap(self.elements) {
            Ok(mut elements) => std::mem::take(&mut elements.values[0]),
            Err(shared) => shared.values[0].clone(),
        }
    }

    /// Every value row by row, the repeated ones included.
    pub(crate) fn iter(&self) -> impl Iterator<Item = &CellValue> {
        let values = self.values();
        let last_row = &values[values.len() - self.columns..];
        let repeated = self.rows - self.stored_rows();
        values
            .iter()
            .chain(std::iter::repeat_n(last_row, repeated).flatten())
    }
}

/// A rectangle of cells on one sheet.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct ReferenceArea {
    /// The sheet, or `None` for the one of the formula.
    pub(crate) sheet: Option<String>,
    pub(crate) area: CellArea,
}

/// One or more areas of cells.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Reference {
    areas: Vec<ReferenceArea>,
    /// Whether the areas are the same cells of consecutive sheets, written as one
    /// reference such as `Jan:Mar!A1`.
    spans_sheets: bool,
}

impl Reference {
    /// The range from `start` to `end`; #REF! when it lies outside the grid or
    /// its ends are on different sheets.
    fn between(start: &CellReference, end: &CellReference) -> Value {
        match range_area(start, end) {
            Some(area) if !spans_sheets(start, end) => {
                Value::Reference(Self::single(start.sheet.clone(), area))
            }
            _ => Value::error("#REF!"),
        }
    }

    /// The cells of `span` on each of its sheets.
    fn of_span(span: &SheetSpan) -> Result<Value> {
        let (Some(sheets), Some(area)) = (span.sheets(), range_area(&span.start, &span.end)) else {
            return Ok(Value::error("#REF!"));
        };
        let mut areas = Vec::new();
        areas
            .try_reserve_exact(sheets.len())
            .map_err(|_| range_allocation_error())?;
        areas.extend(sheets.iter().map(|sheet| ReferenceArea {
            sheet: Some(sheet.clone()),
            area,
        }));
        Ok(Value::Reference(Self {
            areas,
            spans_sheets: true,
        }))
    }

    /// The reference that [`to_expr`](Self::to_expr) made `expr` from, or
    /// `None` when `expr` is something else.
    pub(crate) fn of_argument(expr: &Expr) -> Option<Self> {
        let mut areas = Vec::new();
        let mut next = Some(expr);
        while let Some(expr) = next.take() {
            let (start, end) = match expr {
                Expr::ReferenceOp { left, right, .. } => {
                    next = Some(left);
                    match &**right {
                        Expr::Range { start, end } => (start, end),
                        Expr::CellRef(cell) => (cell, cell),
                        _ => return None,
                    }
                }
                Expr::Range { start, end } => (start, end),
                Expr::CellRef(cell) => (cell, cell),
                _ => return None,
            };
            areas.push(ReferenceArea {
                sheet: start.sheet.clone(),
                area: range_area(start, end)?,
            });
        }
        areas.reverse();
        Self::from_areas(areas)
    }

    /// The expression that names the areas: a cell, a range, or a union.
    fn to_expr(&self) -> Result<Expr> {
        let mut union: Option<Expr> = None;
        for area in &self.areas {
            let area = area.to_expr()?;
            union = Some(match union {
                None => area,
                Some(left) => Expr::ReferenceOp {
                    op: ReferenceOperator::Union,
                    left: Box::new(left),
                    right: Box::new(area),
                },
            });
        }
        Ok(union.unwrap_or(Expr::Missing))
    }

    /// A reference to one area.
    pub(crate) fn single(sheet: Option<String>, area: CellArea) -> Self {
        Self {
            areas: vec![ReferenceArea { sheet, area }],
            spans_sheets: false,
        }
    }

    pub(crate) fn areas(&self) -> &[ReferenceArea] {
        &self.areas
    }

    /// The area, or `None` when there are several.
    pub(crate) fn only_area(&self) -> Option<&ReferenceArea> {
        match self.areas.as_slice() {
            [area] => Some(area),
            _ => None,
        }
    }

    /// The areas of `self` and then those of `other`.
    pub(crate) fn union(mut self, other: Self) -> Result<Self> {
        self.areas
            .try_reserve(other.areas.len())
            .map_err(|_| range_allocation_error())?;
        self.areas.extend(other.areas);
        Ok(self)
    }

    /// The reference to `areas`, or `None` when there are none.
    pub(crate) fn from_areas(areas: Vec<ReferenceArea>) -> Option<Self> {
        (!areas.is_empty()).then_some(Self {
            areas,
            spans_sheets: false,
        })
    }
}

impl ReferenceArea {
    /// The range or cell that names the area.
    pub(crate) fn to_expr(&self) -> Result<Expr> {
        let origin = CellReference {
            col: String::new(),
            row: 1,
            abs_col: false,
            abs_row: false,
            sheet: self.sheet.clone(),
        };
        let range = area_range(&origin, self.area)?;
        Ok(match range {
            Expr::Range { start, .. } if self.area.len() == 1 => Expr::CellRef(start),
            range => range,
        })
    }

    /// The cells that both areas hold, if they are on one sheet.
    pub(crate) fn intersection(&self, other: &Self) -> Option<Self> {
        let area = CellArea {
            min_col: self.area.min_col.max(other.area.min_col),
            min_row: self.area.min_row.max(other.area.min_row),
            max_col: self.area.max_col.min(other.area.max_col),
            max_row: self.area.max_row.min(other.area.max_row),
        };
        (!area.is_empty()).then(|| Self {
            sheet: self.sheet.clone(),
            area,
        })
    }
}

/// The rows and columns that the result of an operation on `shapes` has: the
/// largest of each. One row or column repeats; other missing elements are #N/A.
pub(crate) fn common_shape(shapes: impl Iterator<Item = (usize, usize)>) -> (usize, usize) {
    shapes.fold((1, 1), |(rows, columns), shape| {
        (rows.max(shape.0), columns.max(shape.1))
    })
}

/// An operand that takes part in an operation element by element.
pub(crate) enum Operand {
    Scalar(CellValue),
    Array(ArrayValue),
}

impl Operand {
    /// The value, or the first one of an array.
    pub(crate) fn into_first(self) -> CellValue {
        match self {
            Self::Scalar(value) => value,
            Self::Array(array) => array.into_first(),
        }
    }

    pub(crate) fn shape(&self) -> (usize, usize) {
        match self {
            Self::Scalar(_) => (1, 1),
            Self::Array(array) => (array.rows, array.columns),
        }
    }

    /// The value at the 0-based `row` and `column` of the result, or `None`
    /// when the operand has no such element.
    pub(crate) fn get(&self, row: usize, column: usize) -> Option<&CellValue> {
        let array = match self {
            Self::Scalar(value) => return Some(value),
            Self::Array(array) => array,
        };
        let row = if array.rows == 1 { 0 } else { row };
        let column = if array.columns == 1 { 0 } else { column };
        (row < array.rows && column < array.columns).then(|| array.get(row, column))
    }

    /// What the cell in the 0-based `row` and `column` of the cells that an array
    /// formula fills shows: #N/A where the result has no element, and 0 for a blank.
    pub(crate) fn shown(&self, row: usize, column: usize) -> CellValue {
        self.get(row, column)
            .cloned()
            .map_or_else(not_available, blank_as_zero)
    }

    /// The number of values that the operand stores.
    pub(crate) fn stored_len(&self) -> u64 {
        match self {
            Self::Scalar(_) => 1,
            Self::Array(array) => array.values().len() as u64,
        }
    }

    /// The operand without the elements after the first `rows` rows and `columns`
    /// columns.
    fn cut(self, rows: usize, columns: usize) -> Self {
        match self {
            Self::Array(array) => Self::Array(array.cut(rows, columns)),
            scalar => scalar,
        }
    }

    fn values_mut(&mut self) -> &mut [CellValue] {
        match self {
            Self::Scalar(value) => std::slice::from_mut(value),
            Self::Array(array) => array.values_mut(),
        }
    }

    /// How many rows of a result with `rows` rows differ, as far as this
    /// operand decides: those after them equal the last one.
    fn distinct_rows(&self, rows: usize) -> usize {
        match self {
            Self::Array(array) if array.rows > 1 => {
                let missing = usize::from(array.rows < rows);
                if missing == 1 {
                    array.rows + 1
                } else {
                    array.stored_rows()
                }
            }
            _ => 1,
        }
    }
}

impl From<Operand> for Value {
    fn from(operand: Operand) -> Self {
        match operand {
            Operand::Scalar(value) => Self::Scalar(value),
            Operand::Array(array) => Self::Array(array),
        }
    }
}

/// The rows, stored rows, and columns of the result of an operation on
/// `operands`.
pub(crate) fn result_shape(operands: &[Operand]) -> (usize, usize, usize) {
    let (rows, columns) = common_shape(operands.iter().map(Operand::shape));
    let stored = operands
        .iter()
        .map(|operand| operand.distinct_rows(rows))
        .max()
        .unwrap_or(1);
    (rows, stored.min(rows), columns)
}

/// Weights of the frames below in units of the native recursion ceiling; see
/// `NATIVE_RECURSION_LIMIT` in the evaluator.
/// Measured without WebAssembly, relative to the frames of a scalar call, which
/// weigh 20: about 0.7 KB a level against 0.5 KB.
const VALUE_FRAME_WEIGHT: u64 = 30;
/// The weight that the body of IF and of similar functions adds, which evaluates
/// its arguments itself: up to 1.7 KB a level in all.
const LAZY_FRAME_WEIGHT: u64 = 40;
/// The levels of evaluation that one level here counts as. Its frames take up to
/// 5.6 KB of stack without optimization, so 1,024 levels fit in the 2 MiB of a
/// Rust thread.
const VALUE_LEVELS: usize = 4;
/// The work that one element costs, in units of matching work.
const ELEMENT_WORK: u64 = 8;
/// Ranges up to this many cells are read without asking for the used ones.
const WALKED_CELLS: u64 = 256;

/// A function call whose arguments are evaluated.
pub(crate) struct EvaluatedCall {
    /// Values, arrays as [`Expr::Array`], and references.
    arguments: ReleaseOnDrop<Vec<Expr>>,
    /// The arrays among the arguments that take one value, by position.
    spread: Vec<(usize, Operand)>,
    /// What the elements of an array of references in `spread` count, by position.
    references: Vec<(usize, Vec<ReferenceArea>)>,
    /// The result, when an argument decides it: #VALUE! for a reference to several
    /// cells where the parameter takes none, or what the function gives for a
    /// lambda.
    result: Option<CellValue>,
}

impl EvaluatedCall {
    /// A call that gets `count` arguments.
    pub(crate) fn new(count: usize) -> Self {
        Self {
            arguments: ReleaseOnDrop(Vec::with_capacity(count)),
            spread: Vec::new(),
            references: Vec::new(),
            result: None,
        }
    }
}

/// The expression that gives `value` again. A blank is `+` before nothing, so that
/// a function can tell it from an omitted argument, as Excel does.
fn literal(value: CellValue) -> Expr {
    match value {
        CellValue::Number(number) | CellValue::Date(number) => Expr::Number(number),
        CellValue::String(text) => Expr::String(text),
        CellValue::Bool(truth) => Expr::Bool(truth),
        CellValue::Error(code) => Expr::Error(code),
        CellValue::RichString(_) => Expr::String(coerce_to_string(&value)),
        CellValue::Empty | CellValue::Formula { .. } => Expr::UnaryOp {
            op: UnaryOperator::Pos,
            operand: Box::new(Expr::Missing),
        },
    }
}

/// The left operand, operand, or inner expression of an operator, also of one
/// between references, or of parentheses.
fn leading_operand(expr: &Expr) -> Option<&Expr> {
    match expr {
        Expr::Paren(inner) => Some(inner),
        Expr::UnaryOp { operand, .. } => Some(operand),
        Expr::BinaryOp { left, .. } | Expr::ReferenceOp { left, .. } => Some(left),
        _ => None,
    }
}

fn not_available() -> CellValue {
    CellValue::Error("#N/A".to_string())
}

/// Array calculation. Everything here takes the place of
/// [`Evaluator::eval_expr`] for formulas in which an array or a calculated
/// reference occurs; the functions and operators are the same.
impl Evaluator<'_> {
    /// The value that the formula `expr` shows in its cell: the first element of
    /// an array.
    #[inline(never)]
    pub(crate) fn eval_array_formula(&mut self, expr: &Expr, mode: Mode) -> Result<CellValue> {
        if !self.at_root() {
            return self.eval_result(expr, mode).map(Operand::into_first);
        }
        let result = self.run_root(expr, |evaluator| evaluator.eval_result(expr, mode));
        result.map(|operand| {
            let mut value = operand.into_first();
            normalize_zero(&mut value);
            value
        })
    }

    /// Every element of the result of `expr` as an array formula, one for a single
    /// value. `mode` is one of an array formula.
    fn eval_array_values(&mut self, expr: &Expr, mode: Mode) -> Result<ArrayValue> {
        let operand = if self.at_root() {
            self.run_root(expr, |evaluator| evaluator.eval_result(expr, mode))?
        } else {
            self.eval_result(expr, mode)?
        };
        let mut array = match operand {
            Operand::Array(array) => array,
            Operand::Scalar(value) => {
                let mut array = self.new_array(1, 1, 1)?;
                array.values_mut().fill(value);
                array
            }
        };
        array.values_mut().iter_mut().for_each(normalize_zero);
        Ok(array)
    }

    /// The rows of the result of the array formula `expr`, which is one row with one
    /// element for a single value.
    pub(crate) fn eval_array_rows(
        &mut self,
        expr: &Expr,
        mode: Mode,
    ) -> Result<Vec<Vec<CellValue>>> {
        let elements = self.eval_array_values(expr, mode)?;
        let (rows, columns) = (elements.rows, elements.columns);
        let count = (rows as u64).saturating_mul(columns as u64);
        self.budget
            .check_array_elements(MAX_ARRAY_ELEMENTS, count)?;
        self.budget
            .charge_output_bytes((count + rows as u64).saturating_mul(CELL_VALUE_SLOT_BYTES))?;
        let mut result = Vec::new();
        result
            .try_reserve_exact(rows)
            .map_err(|_| range_allocation_error())?;
        for row in 0..rows {
            let mut values = Vec::new();
            values
                .try_reserve_exact(columns)
                .map_err(|_| range_allocation_error())?;
            for column in 0..columns {
                let value = elements.get(row, column);
                self.budget.charge_output_bytes(text_bytes(value))?;
                values.push(value.clone());
            }
            result.push(values);
        }
        Ok(result)
    }

    /// Every element that the array formula `expr` gives when it fills the cells
    /// of `area`, as far as they show it.
    pub(crate) fn eval_elements(&mut self, expr: &Expr, area: CellArea) -> Result<Operand> {
        let mode = if area.len() == 1 {
            Mode::Formula
        } else {
            Mode::Cells
        };
        let filled = std::mem::replace(&mut self.filled, area);
        let result = if self.at_root() {
            self.run_root(expr, |evaluator| evaluator.eval_result(expr, mode))
        } else {
            self.eval_result(expr, mode)
        };
        self.filled = filled;
        let mut elements = result?.cut(area.height() as usize, area.width() as usize);
        elements.values_mut().iter_mut().for_each(normalize_zero);
        Ok(elements)
    }

    /// Evaluates the formula `expr` of a cell, which shows #CALC! for a lambda.
    fn eval_result(&mut self, expr: &Expr, mode: Mode) -> Result<Operand> {
        match self.eval_value(expr, mode)? {
            Value::Lambda(_) => Ok(Operand::Scalar(CellValue::Error("#CALC!".to_string()))),
            value => self.settle_operand(expr, value, mode),
        }
    }

    /// Evaluates `expr` where a value is expected.
    pub(crate) fn eval_operand(&mut self, expr: &Expr, mode: Mode) -> Result<Operand> {
        let value = self.eval_value(expr, mode)?;
        self.settle_operand(expr, value, mode)
    }

    /// [`settle`](Self::settle) for the value of `expr` where one value is
    /// expected. In an ordinary formula an array that IF, CHOOSE, or INDEX gives
    /// is its first element there, as Excel calculates it.
    ///
    /// The cells that DROP, TAKE, or XLOOKUP gives spread there inside an argument
    /// and intersect elsewhere, which this does not tell apart.
    pub(crate) fn settle_operand(
        &mut self,
        expr: &Expr,
        value: Value,
        mode: Mode,
    ) -> Result<Operand> {
        self.check_selected_cells(expr, &value, mode)?;
        let operand = self.settle(value, mode)?;
        Ok(match operand {
            Operand::Array(array) if mode == Mode::Cell && returns_argument(expr) => {
                Operand::Scalar(array.into_first())
            }
            operand => operand,
        })
    }

    /// Fails when `value` is several cells that `expr`, a call of DROP, TAKE, or
    /// XLOOKUP in an ordinary formula, selected.
    pub(crate) fn check_selected_cells(
        &self,
        expr: &Expr,
        value: &Value,
        mode: Mode,
    ) -> Result<()> {
        if let (Mode::Cell, Value::Reference(reference)) = (mode, value) {
            let is_one_cell = reference
                .only_area()
                .is_some_and(|area| area.area.len() == 1);
            if !is_one_cell && is_call_of(expr, &["DROP", "TAKE", "XLOOKUP"]) {
                return Err(self.cannot_calculate("cells that a function selects"));
            }
        }
        Ok(())
    }

    /// Evaluates `expr`. References stay as they are.
    pub(crate) fn eval_value(&mut self, expr: &Expr, mode: Mode) -> Result<Value> {
        #[cfg(test)]
        ARRAY_STEPS.set(ARRAY_STEPS.get() + 1);
        self.depth += VALUE_LEVELS - 1;
        let result = self.nested(VALUE_FRAME_WEIGHT, |evaluator| {
            evaluator.value_of(expr, mode)
        });
        self.depth -= VALUE_LEVELS - 1;
        result
    }

    /// Only what nested calls repeat stays in this frame.
    #[inline(always)]
    fn value_of(&mut self, expr: &Expr, mode: Mode) -> Result<Value> {
        match expr {
            Expr::Paren(_)
            | Expr::UnaryOp { .. }
            | Expr::BinaryOp { .. }
            | Expr::ReferenceOp { .. } => self.value_of_operators(expr, mode),
            Expr::Function { name, args } => self.value_of_call(name, args, mode),
            Expr::NameValue(formula) => self.value_of_name(formula, mode),
            Expr::Call { callee, args } => lambda::call(callee, args, self, mode),
            expr => self.value_of_leaf(expr, mode),
        }
    }

    /// The value of `formula`, which a name in a formula in `mode` stands for.
    /// Excel calculates it as an array formula, of which the outermost operator
    /// settles as that of a cell does.
    #[inline(never)]
    fn value_of_name(&mut self, formula: &Expr, mode: Mode) -> Result<Value> {
        self.set_whole_sum(is_sum(formula));
        let mode = match mode {
            Mode::Cells => Mode::Cells,
            _ => Mode::Formula,
        };
        self.eval_value(formula, mode)
    }

    /// The value of `expr`, which holds no other expression that is evaluated.
    #[inline(never)]
    fn value_of_leaf(&mut self, expr: &Expr, mode: Mode) -> Result<Value> {
        Ok(match expr {
            Expr::Number(number) => Value::Scalar(finite_number(*number)),
            Expr::String(text) => {
                Value::Scalar(self.charge_output(CellValue::String(text.clone()))?)
            }
            Expr::Bool(truth) => Value::Scalar(CellValue::Bool(*truth)),
            Expr::Error(code) => Value::error(code),
            Expr::Name(name) => lambda::value_of_local(name, mode, self)?,
            Expr::Missing => Value::Scalar(CellValue::Empty),
            Expr::CellRef(cell) => Reference::between(cell, cell),
            Expr::Range { start, end } => Reference::between(start, end),
            Expr::SheetSpan(span) => {
                self.charge_evaluation_work(span.sheets().unwrap_or_default().len() as u64)?;
                Reference::of_span(span)?
            }
            Expr::Array(constant) => {
                let (rows, columns) = (constant.rows(), constant.columns());
                let mut array = self.new_array(rows, rows, columns)?;
                array.values_mut().clone_from_slice(constant.values());
                Value::Array(array)
            }
            _ => return Err(uncalculated_error(expr.uncalculated_node())),
        })
    }

    /// Evaluates `root`, an operator or parentheses.
    ///
    /// The operators nested through their first operands are walked in a loop,
    /// for the same reason as in the evaluation of one value at a time.
    #[inline(never)]
    fn value_of_operators(&mut self, root: &Expr, mode: Mode) -> Result<Value> {
        let whole_sum = self.take_whole_sum();
        let depth = self.depth;
        let result = self.value_of_operator_run(root, mode, whole_sum);
        self.depth = depth;
        result
    }

    fn value_of_operator_run(&mut self, root: &Expr, mode: Mode, whole_sum: bool) -> Result<Value> {
        let mut operators = Vec::new();
        let mut first = root;
        while let Some(inner) = leading_operand(first) {
            if !operators.is_empty() {
                self.enter()?;
            }
            operators.push(first);
            first = inner;
        }
        let mut value = self.eval_value(first, mode)?;
        while let Some(operator) = operators.pop() {
            let settles = whole_sum && operators.is_empty();
            value = self.settle_first(operator, value, mode)?;
            let second = match operator {
                Expr::BinaryOp { right, .. } | Expr::ReferenceOp { right, .. } => {
                    Some(self.eval_value(right, mode)?)
                }
                _ => None,
            };
            value = self.apply_to_values(operator, value, second, mode, settles)?;
            if !operators.is_empty() {
                self.depth -= 1;
            }
        }
        Ok(value)
    }

    /// `first`, the value of the first operand of `operator`, as the operator takes
    /// it: a value, or anything between references and in parentheses.
    #[inline(never)]
    pub(crate) fn settle_first(
        &mut self,
        operator: &Expr,
        first: Value,
        mode: Mode,
    ) -> Result<Value> {
        match operator {
            Expr::UnaryOp { operand, .. } => self.settle_operand(operand, first, mode),
            Expr::BinaryOp { left, .. } => self.settle_operand(left, first, mode),
            _ => return Ok(first),
        }
        .map(Value::from)
    }

    /// The result of `operator` given its operands; `second` is `None` when it has
    /// one.
    #[inline(never)]
    pub(crate) fn apply_to_values(
        &mut self,
        operator: &Expr,
        first: Value,
        second: Option<Value>,
        mode: Mode,
        whole_sum: bool,
    ) -> Result<Value> {
        match (operator, second) {
            (Expr::UnaryOp { op, .. }, _) => {
                let operand = self.settle(first, mode)?;
                self.apply_unary_to(*op, operand)
            }
            (Expr::BinaryOp { op, right, .. }, Some(second)) => {
                let left = self.settle(first, mode)?;
                let right = self.settle_operand(right, second, mode)?;
                self.apply_binary_to(*op, left, right, whole_sum)
            }
            (Expr::ReferenceOp { op, .. }, Some(second)) => {
                self.join_references(*op, first, second)
            }
            _ => Ok(first),
        }
    }

    fn apply_unary_to(&mut self, op: UnaryOperator, operand: Operand) -> Result<Value> {
        match operand {
            Operand::Scalar(value) => self
                .apply_unary(op, &value)
                .or_else(error_into_value)
                .map(Value::Scalar),
            Operand::Array(mut array) => {
                self.charge_elements(array.values().len() as u64)?;
                for value in array.values_mut() {
                    *value = self.apply_unary(op, value).or_else(error_into_value)?;
                }
                Ok(Value::Array(array))
            }
        }
    }

    fn apply_binary_to(
        &mut self,
        op: BinaryOperator,
        left: Operand,
        right: Operand,
        whole_sum: bool,
    ) -> Result<Value> {
        if let (Operand::Scalar(left), Operand::Scalar(right)) = (&left, &right) {
            let value = self
                .apply_binary(op, left, right, whole_sum)
                .or_else(error_into_value)?;
            return Ok(Value::Scalar(self.charge_output(value)?));
        }
        let operands = [left, right];
        self.fill_array(&operands, |evaluator, row, column| {
            let [left, right] = &operands;
            match (left.get(row, column), right.get(row, column)) {
                (Some(left), Some(right)) => evaluator.apply_binary(op, left, right, whole_sum),
                _ => Ok(not_available()),
            }
        })
    }

    /// The array that has an element for each one of `operands`, computed by
    /// `element` from the 0-based row and column. A failure that belongs in a
    /// cell becomes the element.
    pub(crate) fn fill_array(
        &mut self,
        operands: &[Operand],
        mut element: impl FnMut(&mut Self, usize, usize) -> Result<CellValue>,
    ) -> Result<Value> {
        let (rows, stored_rows, columns) = result_shape(operands);
        let mut array = self.new_array(rows, stored_rows, columns)?;
        let values = array.values_mut();
        for row in 0..stored_rows {
            for column in 0..columns {
                let value = element(self, row, column).or_else(error_into_value)?;
                let value = match value {
                    CellValue::String(_) => self.charge_output(value)?,
                    value => value,
                };
                values[row * columns + column] = value;
            }
        }
        Ok(Value::Array(array))
    }

    /// An array of `rows` rows without values, of which the last one of
    /// `stored_rows` repeats. Checks and charges its elements before memory is
    /// reserved.
    pub(crate) fn new_array(
        &mut self,
        rows: usize,
        stored_rows: usize,
        columns: usize,
    ) -> Result<ArrayValue> {
        let live = self.live_elements.get_or_insert_with(Arc::default).clone();
        let count = (stored_rows as u64).saturating_mul(columns as u64);
        self.budget
            .check_array_elements(MAX_ARRAY_ELEMENTS, count)?;
        self.budget.check_array_elements(
            MAX_LIVE_ELEMENTS,
            live.load(Ordering::Relaxed).saturating_add(count),
        )?;
        self.charge_elements(count)?;
        let mut values = Vec::new();
        values
            .try_reserve_exact(count as usize)
            .map_err(|_| range_allocation_error())?;
        values.resize(count as usize, CellValue::Empty);
        ArrayValue::new(rows, columns, values)
            .map(|array| array.leased(&live))
            .ok_or_else(|| Error::Internal("formula array without elements".to_string()))
    }

    /// Counts `count` more elements among those that the calculation holds, until the
    /// result is dropped.
    pub(crate) fn hold_elements(&mut self, count: u64) -> Result<Lease> {
        let live = self.live_elements.get_or_insert_with(Arc::default).clone();
        let all = live
            .fetch_add(count, Ordering::Relaxed)
            .saturating_add(count);
        let lease = Lease { live, count };
        self.budget.check_array_elements(MAX_LIVE_ELEMENTS, all)?;
        Ok(lease)
    }

    /// Charges the work of going through `count` elements.
    pub(crate) fn charge_elements(&self, count: u64) -> Result<()> {
        self.budget
            .charge_match_work(count.saturating_mul(ELEMENT_WORK))
    }

    /// Checks and charges a walk over every element of `array`. A repeated one
    /// costs a unit of matching work.
    pub(crate) fn charge_walk(&self, array: &ArrayValue) -> Result<()> {
        let count = (array.rows as u64).saturating_mul(array.columns as u64);
        self.budget
            .check_array_elements(MAX_WALKED_ELEMENTS, count)?;
        let stored = array.values().len() as u64;
        self.charge_elements(stored)?;
        self.budget.charge_match_work(count - stored)
    }

    /// `value` where a value is expected: a reference gives one cell or the
    /// array of its cells, as `mode` tells, and #VALUE! when it has several
    /// areas or, for one cell, none in the row or column of the formula. The same
    /// cells of several sheets give #REF!, and a lambda #VALUE!.
    pub(crate) fn settle(&mut self, value: Value, mode: Mode) -> Result<Operand> {
        let reference = match value {
            Value::Scalar(value) => return Ok(Operand::Scalar(value)),
            Value::Array(array) => return Ok(Operand::Array(array)),
            Value::Reference(reference) => reference,
            Value::Lambda(_) => {
                return Ok(Operand::Scalar(CellValue::Error("#VALUE!".to_string())));
            }
        };
        if reference.spans_sheets {
            return Ok(Operand::Scalar(CellValue::Error("#REF!".to_string())));
        }
        let Some(area) = reference.only_area() else {
            return Ok(Operand::Scalar(CellValue::Error("#VALUE!".to_string())));
        };
        let offset = match mode {
            _ if area.area.len() == 1 => Some(0),
            Mode::Cell => self.intersected_offset(area.area),
            Mode::Argument | Mode::Formula | Mode::Cells => {
                return self.read_elements(area).map(Operand::Array)
            }
        };
        Ok(Operand::Scalar(match offset {
            Some(offset) => self.read_cell(area, offset)?,
            None => CellValue::Error("#VALUE!".to_string()),
        }))
    }

    /// The value of the cell at the row-major `offset` of `area`.
    pub(crate) fn read_cell(&mut self, area: &ReferenceArea, offset: u64) -> Result<CellValue> {
        let sheet = self.sheet_of(area);
        let width = area.area.width();
        let col = area.area.min_col + (offset % width) as u32;
        let row = area.area.min_row + (offset / width) as u32;
        let value = self.resolve_cell(&sheet, col, row, RANGE_CELL_FRAME_WEIGHT)?;
        Ok(element(value))
    }

    fn sheet_of(&self, area: &ReferenceArea) -> String {
        area.sheet
            .as_deref()
            .unwrap_or_else(|| self.current_sheet())
            .to_string()
    }

    /// The array of the cells of `area`. The blank rows after the last used one
    /// take the place of one row.
    fn read_elements(&mut self, reference: &ReferenceArea) -> Result<ArrayValue> {
        let area = reference.area;
        let sheet = self.sheet_of(reference);
        let (width, height) = (area.width() as usize, area.height() as usize);
        let mut used = Vec::new();
        let is_listed = area.len() > WALKED_CELLS
            && matches!(
                self.provider.occupied_cells(&sheet, area, &mut used),
                Ok(OccupiedCells::Listed)
            );
        let stored_rows = if is_listed {
            used.retain(|&(col, row)| area.contains(col, row));
            let rows = used.iter().map(|&(_, row)| row - area.min_row + 1);
            height.min(rows.max().unwrap_or(0) as usize + 1)
        } else {
            height
        };
        let mut array = self.new_array(height, stored_rows, width)?;
        let count = array.values().len() as u64;
        self.budget.charge_range_cells(count)?;
        self.budget
            .charge_formula_read_bytes(count.saturating_mul(CELL_VALUE_SLOT_BYTES))?;
        let values = array.values_mut();
        let mut read = |evaluator: &mut Self, col: u32, row: u32| -> Result<()> {
            let value = evaluator.resolve_cell(&sheet, col, row, RANGE_CELL_FRAME_WEIGHT)?;
            let offset = (row - area.min_row) as usize * width + (col - area.min_col) as usize;
            values[offset] = element(value);
            Ok(())
        };
        if is_listed {
            for (col, row) in used {
                read(self, col, row)?;
            }
        } else {
            for row in area.min_row..=area.max_row {
                for col in area.min_col..=area.max_col {
                    read(self, col, row)?;
                }
            }
        }
        Ok(array)
    }

    /// The result of the operator `op` between references.
    fn join_references(
        &mut self,
        op: ReferenceOperator,
        left: Value,
        right: Value,
    ) -> Result<Value> {
        let (left, right) = match (left, right) {
            (Value::Scalar(CellValue::Error(code)), _)
            | (_, Value::Scalar(CellValue::Error(code))) => return Ok(Value::error(&code)),
            (Value::Reference(left), Value::Reference(right)) => (left, right),
            _ => return Ok(Value::error("#VALUE!")),
        };
        let (count, other) = (left.areas().len() as u64, right.areas().len() as u64);
        let areas = match op {
            ReferenceOperator::Intersection => count.saturating_mul(other),
            _ => count + other,
        };
        self.budget
            .check_array_elements(MAX_REFERENCE_AREAS, areas)?;
        self.charge_evaluation_work(areas)?;
        match op {
            ReferenceOperator::Union => left.union(right).map(Value::Reference),
            ReferenceOperator::Range => Ok(self.range_between(&left, &right)),
            ReferenceOperator::Intersection => {
                let mut shared = Vec::new();
                for left in left.areas() {
                    for right in right.areas() {
                        if !self.on_one_sheet(left, right) {
                            return Ok(Value::error("#VALUE!"));
                        }
                        shared.extend(left.intersection(right));
                    }
                }
                Ok(match Reference::from_areas(shared) {
                    Some(reference) => Value::Reference(reference),
                    None => Value::error("#NULL!"),
                })
            }
        }
    }

    fn on_one_sheet(&self, left: &ReferenceArea, right: &ReferenceArea) -> bool {
        let sheet = |area: &'_ ReferenceArea| area.sheet.clone();
        match (sheet(left), sheet(right)) {
            (None, None) => true,
            (left, right) => crate::sheet::sheet_names_equal(
                left.as_deref().unwrap_or_else(|| self.current_sheet()),
                right.as_deref().unwrap_or_else(|| self.current_sheet()),
            ),
        }
    }

    /// The smallest range that holds every area of both references.
    fn range_between(&self, left: &Reference, right: &Reference) -> Value {
        let mut areas = left.areas().iter().chain(right.areas());
        let Some(first) = areas.next() else {
            return Value::error("#VALUE!");
        };
        let mut all = first.area;
        for other in areas {
            if !self.on_one_sheet(first, other) {
                return Value::error("#VALUE!");
            }
            all = CellArea {
                min_col: all.min_col.min(other.area.min_col),
                min_row: all.min_row.min(other.area.min_row),
                max_col: all.max_col.max(other.area.max_col),
                max_row: all.max_row.max(other.area.max_row),
            };
        }
        Value::Reference(Reference::single(first.sheet.clone(), all))
    }

    /// Calls the function `name` as an array calculation.
    #[inline(never)]
    fn value_of_call(&mut self, name: &str, args: &[Expr], mode: Mode) -> Result<Value> {
        let Some(builtin) = functions::resolve_function(name) else {
            return lambda::call_local(name, args, self, mode);
        };
        if let ArrayBody::Lazy(body) = builtin.array_body {
            self.enter_native(LAZY_FRAME_WEIGHT)?;
            let result = body(args, self, mode);
            self.leave_native(LAZY_FRAME_WEIGHT);
            return result.or_else(|error| error_into_value(error).map(Value::Scalar));
        }
        let call = self.eval_arguments(name, &builtin, args, mode)?;
        self.finish_call(&builtin, call, mode)
    }

    /// The result of `call` of `builtin`.
    #[inline(never)]
    pub(crate) fn finish_call(
        &mut self,
        builtin: &Builtin,
        call: EvaluatedCall,
        mode: Mode,
    ) -> Result<Value> {
        if let Some(result) = call.result {
            return Ok(Value::Scalar(result));
        }
        if call.spread.is_empty() {
            return self.call_evaluated(builtin, &call.arguments, mode);
        }
        self.spread_call(builtin, call, mode)
    }

    /// Calls `builtin` once with evaluated arguments.
    fn call_evaluated(
        &mut self,
        builtin: &Builtin,
        arguments: &[Expr],
        mode: Mode,
    ) -> Result<Value> {
        if let ArrayBody::Evaluated(body) = builtin.array_body {
            let (result, _) =
                self.call_builtin(builtin, |evaluator| body(arguments, evaluator, mode));
            return result.or_else(|error| error_into_value(error).map(Value::Scalar));
        }
        let (result, rejected) =
            self.call_builtin(builtin, |evaluator| (builtin.func)(arguments, evaluator));
        let value = function_value(result, rejected)?;
        Ok(Value::Scalar(self.charge_output(value)?))
    }

    /// Calls `builtin` for each element of the arrays among its arguments.
    fn spread_call(&mut self, builtin: &Builtin, call: EvaluatedCall, mode: Mode) -> Result<Value> {
        let EvaluatedCall {
            mut arguments,
            spread,
            references,
            ..
        } = call;
        let (positions, mut operands): (Vec<usize>, Vec<Operand>) = spread.into_iter().unzip();
        if mode == Mode::Cells && !references.is_empty() {
            // For these Excel calls the function in every cell, with #N/A for a missing
            // criterion. An array of all cells gives the result their number.
            let (height, width) = (self.filled.height(), self.filled.width());
            let is_short = |length: usize, filled: u64| length > 1 && (length as u64) < filled;
            let is_any_short = operands.iter().any(|operand| {
                let (rows, columns) = operand.shape();
                is_short(rows, height) || is_short(columns, width)
            });
            if is_any_short {
                let cells = self.new_array(height as usize, height as usize, width as usize)?;
                operands.push(Operand::Array(cells));
            }
        }
        self.fill_array(&operands, |evaluator, row, column| {
            for (&position, operand) in positions.iter().zip(&operands) {
                let value = operand.get(row, column).cloned();
                let value = value.unwrap_or_else(not_available);
                let areas = references.iter().find(|(index, _)| *index == position);
                arguments[position] = match areas {
                    Some((_, areas)) => {
                        let parameter = builtin.parameters.get(position);
                        evaluator.element_reference(parameter, areas, value)?
                    }
                    None => literal(value),
                };
            }
            let value = evaluator.call_evaluated(builtin, &arguments, mode)?;
            evaluator.settle(value, mode).map(Operand::into_first)
        })
    }

    /// Evaluates the arguments of `builtin` from left to right, each as its
    /// parameter takes it.
    fn eval_arguments(
        &mut self,
        name: &str,
        builtin: &Builtin,
        args: &[Expr],
        mode: Mode,
    ) -> Result<EvaluatedCall> {
        let mut call = EvaluatedCall::new(args.len());
        for (index, arg) in args.iter().enumerate() {
            let parameter = builtin.parameters.get(index);
            let references = match parameter {
                Parameter::FirstCell | Parameter::Reference => {
                    let name = functions::plain_name(name);
                    if functions::spreads_references(&name) {
                        self.eval_references(arg, parameter.mode(mode))?
                    } else {
                        None
                    }
                }
                _ => None,
            };
            let value = match references {
                Some(Referred::Several(array)) => {
                    call.arguments.push(Expr::Missing);
                    call.spread.push((index, array.elements));
                    call.references.push((index, array.areas));
                    continue;
                }
                Some(Referred::One(value)) => value,
                None => self.eval_value(arg, parameter.mode(mode))?,
            };
            self.take_argument(&mut call, name, builtin, (index, arg), value, mode)?;
        }
        Ok(call)
    }

    /// Adds the argument `arg` at `index`, whose value is `value`, to `call` of the
    /// function `name`. `outer` is the mode of the call.
    pub(crate) fn take_argument(
        &mut self,
        call: &mut EvaluatedCall,
        name: &str,
        builtin: &Builtin,
        (index, arg): (usize, &Expr),
        value: Value,
        outer: Mode,
    ) -> Result<()> {
        let parameter = builtin.parameters.get(index);
        match value {
            Value::Reference(reference)
                if reference.spans_sheets
                    && (parameter.takes_whole() || parameter == Parameter::FirstCell) =>
            {
                call.arguments.push(self.sheets_argument(name, &reference)?);
                Ok(())
            }
            Value::Lambda(_) => {
                match lambda::result_for_lambda(&functions::plain_name(name)) {
                    Some(result) => call.result = Some(result),
                    None if builtin.gives_array => {
                        return Err(self.cannot_calculate("an array of functions"));
                    }
                    None => call.arguments.push(Expr::Error("#VALUE!".to_string())),
                }
                Ok(())
            }
            value => self.add_argument(call, builtin, (index, arg), value, outer),
        }
    }

    /// Calls the function `name` with `values`, of which `None` is an omitted
    /// argument.
    pub(crate) fn call_with_values(
        &mut self,
        name: &str,
        values: Vec<Option<Value>>,
        mode: Mode,
    ) -> Result<Value> {
        let mut args = ReleaseOnDrop(Vec::with_capacity(values.len()));
        for value in values {
            args.push(match value {
                Some(value) => self.whole(value)?,
                None => Expr::Missing,
            });
        }
        self.value_of_call(name, &args, mode)
    }

    /// The value of `expr`, a call of INDIRECT or OFFSET, where an array of references
    /// can be used. `None` for any other expression.
    #[inline(never)]
    pub(crate) fn eval_references(&mut self, expr: &Expr, mode: Mode) -> Result<Option<Referred>> {
        if !is_call_of(expr, &["INDIRECT", "OFFSET"]) {
            return Ok(None);
        }
        self.nested(
            VALUE_FRAME_WEIGHT + LAZY_FRAME_WEIGHT,
            |evaluator| match referred(unwrapped(expr), evaluator, mode) {
                Err(error) => {
                    error_into_value(error).map(|value| Some(Referred::One(Value::Scalar(value))))
                }
                referred => referred,
            },
        )
    }

    /// The argument for `parameter` that `value`, the element of an array of
    /// references, stands for: one of `areas`, or an error value.
    fn element_reference(
        &mut self,
        parameter: Parameter,
        areas: &[ReferenceArea],
        value: CellValue,
    ) -> Result<Expr> {
        let area = match value {
            CellValue::Number(index) => areas.get(index as usize),
            _ => None,
        };
        match area {
            None => Ok(literal(value)),
            Some(area) if parameter == Parameter::FirstCell => self.read_cell(area, 0).map(literal),
            Some(area) => area.to_expr(),
        }
    }

    /// Adds the argument `arg` at `index`, whose value is `value`, to `call` in
    /// the form that its parameter takes. `outer` is the mode of the call.
    #[inline(never)]
    fn add_argument(
        &mut self,
        call: &mut EvaluatedCall,
        builtin: &Builtin,
        (index, arg): (usize, &Expr),
        value: Value,
        outer: Mode,
    ) -> Result<()> {
        let parameter = builtin.parameters.get(index);
        let mode = parameter.mode(outer);
        let argument = match (parameter, value) {
            (_, Value::Scalar(CellValue::Empty))
                if matches!(arg, Expr::Missing) && parameter != Parameter::ArrayTable =>
            {
                Expr::Missing
            }
            (_, Value::Reference(reference))
                if parameter.takes_whole() && reference.only_area().is_none() =>
            {
                self.areas_argument(builtin.unions, reference)?
            }
            (Parameter::Reference | Parameter::Position, Value::Array(_)) => {
                Expr::Error("#VALUE!".to_string())
            }
            (Parameter::Reference | Parameter::Position, Value::Scalar(value))
                if !matches!(value, CellValue::Error(_)) =>
            {
                Expr::Error("#VALUE!".to_string())
            }
            (Parameter::Table, Value::Scalar(value)) if !matches!(value, CellValue::Error(_)) => {
                literal(not_available())
            }
            (Parameter::ArrayTable, Value::Scalar(value))
                if !matches!(value, CellValue::Error(_)) =>
            {
                let mut array = self.new_array(1, 1, 1)?;
                array.values_mut()[0] = value;
                self.whole(Value::Array(array))?
            }
            (_, value) if parameter.takes_whole() => self.whole(value)?,
            (Parameter::Whole, value) => {
                let value = self.settle_operand(arg, value, mode)?;
                self.whole(value.into())?
            }
            (Parameter::FirstCell, Value::Reference(reference)) => {
                literal(self.read_cell(&reference.areas()[0], 0)?)
            }
            (Parameter::NoReference, Value::Reference(reference))
                if reference.only_area().is_none_or(|area| area.area.len() > 1) =>
            {
                call.result = Some(CellValue::Error("#VALUE!".to_string()));
                Expr::Missing
            }
            (Parameter::Element | Parameter::Selector, value)
                if !(outer == Mode::Cells
                    || parameter == Parameter::Selector && outer != Mode::Cell
                    || gives_spread(arg)) =>
            {
                literal(self.settle(value, mode)?.into_first())
            }
            (_, value) => match self.settle_argument(parameter, arg, value, mode)? {
                Operand::Scalar(value) => literal(value),
                array => {
                    call.spread.push((index, array));
                    Expr::Missing
                }
            },
        };
        call.arguments.push(argument);
        Ok(())
    }

    /// [`settle_operand`](Self::settle_operand) for an argument. N and T use
    /// every element of an array, wherever it comes from.
    fn settle_argument(
        &mut self,
        parameter: Parameter,
        arg: &Expr,
        value: Value,
        mode: Mode,
    ) -> Result<Operand> {
        match parameter {
            Parameter::FirstCell | Parameter::Element | Parameter::Selector => {
                self.settle(value, mode)
            }
            _ => self.settle_operand(arg, value, mode),
        }
    }

    /// The argument for a parameter that takes a reference as a whole, given one
    /// to several areas.
    fn areas_argument(&mut self, unions: Unions, reference: Reference) -> Result<Expr> {
        match unions {
            Unions::Areas => reference.to_expr(),
            Unions::Values => self.used_values(&reference, false),
            Unions::Error(code) => Ok(Expr::Error(code.to_string())),
            Unions::Unknown => Ok(Expr::Error("#VALUE!".to_string())),
        }
    }

    /// The argument for a parameter of the function `name` that takes a reference
    /// as a whole, given `reference` to several sheets.
    #[cold]
    #[inline(never)]
    fn sheets_argument(&mut self, name: &str, reference: &Reference) -> Result<Expr> {
        match functions::sheet_spans(&functions::plain_name(name)) {
            Unions::Values => self.used_values(reference, functions::counts_text(name)),
            Unions::Error(code) => Ok(Expr::Error(code.to_string())),
            Unions::Areas | Unions::Unknown => Ok(Expr::Error("#VALUE!".to_string())),
        }
    }

    /// The values in the areas of `reference`, one after the other: an array
    /// without the blank cells, or a blank cell when there are no others.
    ///
    /// With `counts_text` a text is 0 and a logical value 0 or 1, as functions such
    /// as AVERAGEA count them in cells but not in arrays.
    fn used_values(&mut self, reference: &Reference, counts_text: bool) -> Result<Expr> {
        let mut areas = Vec::new();
        let mut count = 0;
        for area in reference.areas() {
            let array = self.read_elements(area)?;
            count += array.values().iter().filter(|value| is_used(value)).count();
            areas.push(array);
        }
        if count == 0 {
            let first = &reference.areas()[0];
            let CellArea {
                min_col, min_row, ..
            } = first.area;
            let cell = CellArea {
                min_col,
                min_row,
                max_col: min_col,
                max_row: min_row,
            };
            return Reference::single(first.sheet.clone(), cell).to_expr();
        }
        let mut result = self.new_array(count, count, 1)?;
        let values = areas.iter_mut().flat_map(|area| area.values_mut());
        let used = values.filter(|value| is_used(value));
        for (slot, value) in result.values_mut().iter_mut().zip(used) {
            *slot = match std::mem::take(value) {
                CellValue::Bool(truth) if counts_text => CellValue::Number(f64::from(truth)),
                CellValue::String(_) if counts_text => CellValue::Number(0.0),
                value => value,
            };
        }
        self.whole(Value::Array(result))
    }

    /// The argument that hands `value` over as a whole.
    fn whole(&mut self, value: Value) -> Result<Expr> {
        Ok(match value {
            Value::Scalar(value) => literal(value),
            Value::Array(array) => Expr::Array(ArrayConstant::of(array)),
            Value::Reference(reference) => reference.to_expr()?,
            Value::Lambda(_) => Expr::Error("#VALUE!".to_string()),
        })
    }
}

/// Whether `expr` is a call of IF, CHOOSE, INDEX, LET, or a lambda, a local name, or
/// the formula of a name, also in parentheses.
pub(crate) fn returns_argument(expr: &Expr) -> bool {
    match unwrapped(expr) {
        Expr::NameValue(_) | Expr::Name(_) | Expr::Call { .. } => true,
        Expr::Function { name, .. } if lambda::is_local(name) => true,
        expr => is_call_of(expr, &["CHOOSE", "IF", "INDEX", "LET"]),
    }
}

/// Whether `expr` is a call of XLOOKUP with several lookup values or modes.
fn looks_up_several(expr: &Expr) -> bool {
    let Expr::Function { name, args } = expr else {
        return false;
    };
    let values = [0, 4, 5].iter().filter_map(|&index| args.get(index));
    functions::strip_function_prefix(name) == "XLOOKUP"
        && values.into_iter().any(|arg| holds(arg, is_several_values))
}

fn is_used(value: &CellValue) -> bool {
    !matches!(value, CellValue::Empty)
}

/// Whether Excel's result of every part of `expr` is known, so that the array
/// calculation may take the place of a stored result. `mode` is the one of the
/// formula.
///
/// Known are the operators and functions with arrays in the places that their
/// [`Parameter`]s name. Not known are, besides structured references that were
/// not resolved, the combinations that this function tests for. `unknown` tells
/// whether unknown functions and names are known to be #NAME?.
pub(crate) fn is_measured(root: &Expr, mode: Mode, unknown: Unknown) -> bool {
    let mut has_locals = false;
    let mut stack = vec![(root, mode, false)];
    while let Some((expr, mode, in_name)) = stack.pop() {
        match expr {
            Expr::Function { name, args } => {
                if lambda::is_local(name) {
                    has_locals = true;
                    stack.extend(args.iter().map(|arg| (arg, mode.of_branch(), in_name)));
                    continue;
                }
                let name = &*functions::plain_name(name);
                let Some(builtin) = functions::builtin(name) else {
                    if unknown == Unknown::NameError {
                        continue;
                    }
                    return false;
                };
                if has_unknown_spread(name, &builtin, args, mode) {
                    return false;
                }
                for (index, arg) in args.iter().enumerate() {
                    let parameter = builtin.parameters.get(index);
                    if !is_measured_argument(name, &builtin, parameter, arg, mode) {
                        return false;
                    }
                    // In a name that an ordinary formula uses, such a parameter
                    // takes the cell of a range in the row of the formula.
                    if in_name && parameter == Parameter::Element && may_give_cells(arg) {
                        return false;
                    }
                    stack.push((arg, parameter.mode(mode), in_name));
                }
            }
            Expr::Name(name) if lambda::is_local(name) => has_locals = true,
            Expr::Name(_) if unknown == Unknown::NameError => {}
            Expr::Name(_) | Expr::TableRef(_) => return false,
            Expr::Call { callee, args } => {
                stack.push((callee, mode.of_branch(), in_name));
                stack.extend(args.iter().map(|arg| (arg, mode.of_branch(), in_name)));
            }
            Expr::SheetSpan(span) => {
                if span.sheets().is_none() || !is_on_grid(&span.start) || !is_on_grid(&span.end) {
                    return false;
                }
            }
            Expr::NameValue(formula) => {
                stack.push(match mode {
                    Mode::Cells => (formula, Mode::Cells, in_name),
                    Mode::Formula => (formula, Mode::Formula, in_name),
                    Mode::Cell | Mode::Argument => (formula, Mode::Formula, true),
                });
            }
            Expr::CellRef(cell) if !is_on_grid(cell) => return false,
            Expr::Range { start, end } if !is_on_grid(start) || !is_on_grid(end) => return false,
            Expr::ReferenceOp { op, left, right } => {
                if *op == ReferenceOperator::Intersection && names_several_sheets(expr) {
                    return false;
                }
                // Excel takes `Jan` in `(Jan:Mar!A1)` for a name.
                if is_sheet_span(left) || is_sheet_span(right) {
                    return false;
                }
                stack.push((left, mode, in_name));
                stack.push((right, mode, in_name));
            }
            Expr::BinaryOp { left, right, .. } => {
                stack.push((left, mode, in_name));
                stack.push((right, mode, in_name));
            }
            Expr::Paren(operand) if is_sheet_span(operand) => return false,
            Expr::UnaryOp { operand, .. } | Expr::Paren(operand) => {
                stack.push((operand, mode, in_name));
            }
            _ => {}
        }
    }
    !has_locals || lambda::declares_its_names(root) && !lambda::collects_line_numbers(root)
}

/// Whether Excel's treatment of `arg` by a `parameter` of the function `name`
/// (uppercase) is known, apart from what is inside `arg`.
fn is_measured_argument(
    name: &str,
    builtin: &Builtin,
    parameter: Parameter,
    arg: &Expr,
    mode: Mode,
) -> bool {
    if parameter.takes_whole() && builtin.unions == Unions::Unknown && has_union(arg) {
        return false;
    }
    if parameter.takes_whole()
        && functions::sheet_spans(name) == Unions::Unknown
        && holds(arg, is_sheet_span)
    {
        return false;
    }
    let returns_array = || returns_argument(arg) && holds(arg, is_several_values);
    let is_array = |expr: &Expr| matches!(expr, Expr::Array(_));
    let returns_constants = || returns_argument(arg) && holds(arg, is_array);
    match parameter {
        // Excel refuses a file with anything else here.
        Parameter::Reference | Parameter::Position => gives_reference(arg),
        // Whether a blank that a branch gives stays blank depends on the place.
        Parameter::Value if name == "ISBLANK" => {
            !(is_branch(arg) && holds(arg, is_array))
                && !(is_branch(arg) && mode != Mode::Cell && holds(arg, is_several_values))
        }
        // The array of a name spreads here, although it is one value elsewhere.
        Parameter::NoReference if matches!(unwrapped(arg), Expr::NameValue(_)) => {
            !holds(arg, is_several_values)
        }
        Parameter::NoReference => mode != Mode::Cell || !returns_constants(),
        Parameter::Stops if matches!(name, "IFERROR" | "IFNA") => {
            mode != Mode::Argument || !returns_constants()
        }
        // AGGREGATE spreads such an array inside SUM, but not on its own.
        Parameter::Cells if name == "AGGREGATE" && mode == Mode::Cell => !returns_constants(),
        // An array of references, of which SUM reads each one on its own.
        Parameter::Cells if mode == Mode::Cells => {
            !(is_call_of(arg, &["INDEX"]) && returns_array())
                && !(is_call_of(arg, &["XLOOKUP"]) && holds(arg, looks_up_several))
        }
        // Only N and T over some functions were measured.
        Parameter::Element | Parameter::Selector if is_call_of(arg, &["N", "T"]) => {
            gives_spread(arg)
                || matches!(arg, Expr::Function { args, .. }
                    if !matches!(args.first(), Some(Expr::Function { .. })))
        }
        Parameter::FirstCell => {
            !matches!(unwrapped(arg), Expr::NameValue(_)) || gives_reference(arg)
        }
        _ => true,
    }
}

/// Whether arrays in several arguments of the function `name` (uppercase) give a
/// result whose rule is not known.
fn has_unknown_spread(name: &str, builtin: &Builtin, args: &[Expr], mode: Mode) -> bool {
    let is_several = |arg: &Expr| holds(arg, is_several_values);
    let is_rejected = |(index, arg): (usize, &Expr)| {
        builtin.parameters.get(index) == Parameter::NoReference
            && (passes_range(arg) || matches!(arg, Expr::Range { .. }))
    };
    let spreads = |index: usize| !builtin.parameters.get(index).takes_whole();
    match name {
        "HLOOKUP" | "VLOOKUP" => {
            mode == Mode::Cells
                && [args.first(), args.get(2)]
                    .iter()
                    .all(|arg| arg.is_some_and(is_several))
        }
        _ => {
            args.iter().enumerate().any(is_rejected)
                && args.iter().enumerate().any(|(index, arg)| {
                    !is_rejected((index, arg)) && spreads(index) && is_several(arg)
                })
        }
    }
}

/// Whether `expr` is no range but can give one: in parentheses, or as what IF,
/// CHOOSE, or INDEX returns.
pub(crate) fn passes_range(expr: &Expr) -> bool {
    let is_wrapped = matches!(
        expr,
        Expr::Paren(_) | Expr::Function { .. } | Expr::NameValue(_)
    );
    is_wrapped
        && gives_reference(expr)
        && holds(expr, |expr| {
            matches!(expr, Expr::Range { .. } | Expr::ReferenceOp { .. })
        })
}

/// Whether `expr` or a part of it passes `test`.
fn holds(expr: &Expr, test: impl Fn(&Expr) -> bool) -> bool {
    let mut stack = vec![expr];
    while let Some(expr) = stack.pop() {
        if test(expr) {
            return true;
        }
        match expr {
            Expr::Function { args, .. } => stack.extend(args),
            Expr::Call { callee, args } => {
                stack.push(callee);
                stack.extend(args);
            }
            Expr::BinaryOp { left, right, .. } | Expr::ReferenceOp { left, right, .. } => {
                stack.push(left);
                stack.push(right);
            }
            Expr::UnaryOp { operand, .. } | Expr::Paren(operand) | Expr::NameValue(operand) => {
                stack.push(operand)
            }
            _ => {}
        }
    }
    false
}

/// Whether `expr` may give the values of several cells, not one that a function
/// has calculated from them.
fn may_give_cells(expr: &Expr) -> bool {
    let mut stack = vec![expr];
    while let Some(expr) = stack.pop() {
        match expr {
            Expr::Array(_) => {}
            expr if is_several_values(expr) => return true,
            Expr::Function { name, args } => {
                let Some(builtin) = functions::resolve_function(name) else {
                    return true;
                };
                let is_calculated = matches!(builtin.array_body, ArrayBody::Same);
                let passed = args.iter().enumerate().filter(|(index, _)| {
                    !(is_calculated && builtin.parameters.get(*index).takes_whole())
                });
                stack.extend(passed.map(|(_, arg)| arg));
            }
            Expr::BinaryOp { left, right, .. } => stack.extend([&**left, &**right]),
            Expr::UnaryOp { operand, .. } | Expr::Paren(operand) | Expr::NameValue(operand) => {
                stack.push(operand);
            }
            _ => {}
        }
    }
    false
}

/// Whether `expr` itself stands for more than one value, or may do so.
fn is_several_values(expr: &Expr) -> bool {
    matches!(
        expr,
        Expr::Array(_) | Expr::Range { .. } | Expr::ReferenceOp { .. } | Expr::SheetSpan(_)
    ) || is_call_of(expr, &["INDIRECT", "OFFSET"])
}

fn is_sheet_span(expr: &Expr) -> bool {
    matches!(expr, Expr::SheetSpan(_))
}

fn has_union(expr: &Expr) -> bool {
    holds(
        expr,
        |expr| matches!(expr, Expr::ReferenceOp { op, .. } if *op == ReferenceOperator::Union),
    )
}

/// Whether the references in `expr` name different sheets.
fn names_several_sheets(expr: &Expr) -> bool {
    let first = std::cell::RefCell::new(None);
    holds(expr, |expr| {
        let (Expr::CellRef(cell) | Expr::Range { start: cell, .. }) = expr else {
            return false;
        };
        let sheet = cell.sheet.clone();
        *first.borrow_mut().get_or_insert_with(|| sheet.clone()) != sheet
    })
}

fn is_on_grid(cell: &CellReference) -> bool {
    (1..=MAX_ROWS).contains(&cell.row) && column_name_to_number(&cell.col).is_ok()
}

/// Whether `expr`, also in parentheses, is a call of a function in `names`.
fn is_call_of(mut expr: &Expr, names: &[&str]) -> bool {
    while let Expr::Paren(inner) = expr {
        expr = inner;
    }
    matches!(expr, Expr::Function { name, .. }
        if names.contains(&functions::strip_function_prefix(name)))
}

/// Whether `expr` is a call of a function that returns one of its arguments.
pub(crate) fn is_branch(expr: &Expr) -> bool {
    is_call_of(expr, &["CHOOSE", "IF", "IFS", "SWITCH"])
}

/// The functions that give a reference, besides those that return an argument.
const REFERENCE_FUNCTIONS: &[&str] = &[
    "DROP",
    "INDEX",
    "INDIRECT",
    "OFFSET",
    "TAKE",
    "TRIMRANGE",
    "XLOOKUP",
];

/// Whether `expr` can give a reference, or is an error value in its place.
fn gives_reference(mut expr: &Expr) -> bool {
    while let Expr::Paren(inner) | Expr::NameValue(inner) = expr {
        expr = inner;
    }
    match expr {
        Expr::CellRef(_)
        | Expr::Range { .. }
        | Expr::ReferenceOp { .. }
        | Expr::SheetSpan(_)
        | Expr::Error(_) => true,
        expr => {
            lambda::passes_reference(expr)
                || is_branch(expr)
                || is_call_of(expr, REFERENCE_FUNCTIONS)
        }
    }
}

/// Whether an array that `arg` gives is spread by a parameter that otherwise
/// takes one element of it: a call of N or T over one of IF, CHOOSE, or INDEX,
/// as in `INDEX(A1:A9,N(IF(1,{1,3})))`.
pub(crate) fn gives_spread(arg: &Expr) -> bool {
    let Expr::Function { name, args } = arg else {
        return false;
    };
    matches!(functions::strip_function_prefix(name), "N" | "T")
        && args.first().is_some_and(returns_argument)
}

/// `value` of a cell as an element of an array.
fn element(value: CellValue) -> CellValue {
    match value {
        CellValue::RichString(_) => CellValue::String(coerce_to_string(&value)),
        value => value,
    }
}

#[cfg(test)]
thread_local! {
    /// How often tests saw [`Evaluator::eval_value`] run.
    pub(crate) static ARRAY_STEPS: std::cell::Cell<u64> = const { std::cell::Cell::new(0) };
}

#[cfg(test)]
mod measured;
