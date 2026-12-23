//! The values that exist inside a formula besides the ones a cell can hold:
//! arrays and references.

use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::Arc;

use crate::cell::CellValue;
use crate::error::{Error, Result};
use crate::formula::ast::{
    ArrayConstant, BinaryOperator, CellReference, Expr, ReferenceOperator, ReleaseOnDrop,
    UnaryOperator,
};
use crate::formula::eval::{
    coerce_to_string, error_into_value, finite_number, function_value, normalize_zero,
    range_allocation_error, range_area, spans_sheets, uncalculated_error, CellArea, Evaluator,
    OccupiedCells, CELL_VALUE_SLOT_BYTES, RANGE_CELL_FRAME_WEIGHT,
};
use crate::formula::functions::lookup::area_range;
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
pub(crate) enum Value {
    /// A value that a cell can hold; never a formula or rich text.
    Scalar(CellValue),
    Array(ArrayValue),
    /// Cells that nothing has read yet.
    Reference(Reference),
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
struct Lease {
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
#[derive(Debug, Clone)]
pub(crate) struct ArrayValue {
    rows: usize,
    columns: usize,
    /// Whole rows, at least one and at most `rows`.
    values: Vec<CellValue>,
    lease: Option<Lease>,
}

impl PartialEq for ArrayValue {
    fn eq(&self, other: &Self) -> bool {
        (self.rows, self.columns, &self.values) == (other.rows, other.columns, &other.values)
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
            values,
            lease: None,
        })
    }

    /// Counts the stored elements in `live` as long as the array exists.
    pub(crate) fn leased(mut self, live: &Arc<AtomicU64>) -> Self {
        let count = self.values.len() as u64;
        live.fetch_add(count, Ordering::Relaxed);
        self.lease = Some(Lease {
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
        self.values.len() / self.columns
    }

    /// The stored values, row by row.
    pub(crate) fn values(&self) -> &[CellValue] {
        &self.values
    }

    pub(crate) fn values_mut(&mut self) -> &mut [CellValue] {
        &mut self.values
    }

    /// The value at the 0-based `row` and `column`, which must exist.
    pub(crate) fn get(&self, row: usize, column: usize) -> &CellValue {
        &self.values[row.min(self.stored_rows() - 1) * self.columns + column]
    }

    /// The top-left value.
    pub(crate) fn into_first(mut self) -> CellValue {
        std::mem::take(&mut self.values[0])
    }

    /// Every value row by row, the repeated ones included.
    pub(crate) fn iter(&self) -> impl Iterator<Item = &CellValue> {
        let last_row = &self.values[self.values.len() - self.columns..];
        let repeated = self.rows - self.stored_rows();
        self.values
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
        (!areas.is_empty()).then_some(Self { areas })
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
struct EvaluatedCall {
    /// Values, arrays as [`Expr::Array`], and references.
    arguments: ReleaseOnDrop<Vec<Expr>>,
    /// The arrays among the arguments that take one value, by position.
    spread: Vec<(usize, Operand)>,
    /// Whether a parameter that takes no reference to several cells got one.
    is_rejected: bool,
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
            return self.eval_operand(expr, mode).map(Operand::into_first);
        }
        let result = self.run_root(expr, |evaluator| evaluator.eval_operand(expr, mode));
        result.map(|operand| {
            let mut value = operand.into_first();
            normalize_zero(&mut value);
            value
        })
    }

    /// Every element that the array formula `expr` gives when it fills the cells
    /// of `area`.
    #[cfg(test)]
    pub(crate) fn eval_elements(&mut self, expr: &Expr, area: CellArea) -> Result<Operand> {
        let mode = if area.len() == 1 {
            Mode::Formula
        } else {
            Mode::Cells
        };
        let filled = std::mem::replace(&mut self.filled, area);
        let result = self.run_root(expr, |evaluator| evaluator.eval_operand(expr, mode));
        self.filled = filled;
        result
    }

    /// Evaluates `expr` where a value is expected.
    pub(crate) fn eval_operand(&mut self, expr: &Expr, mode: Mode) -> Result<Operand> {
        let value = self.eval_value(expr, mode)?;
        self.settle_operand(expr, value, mode)
    }

    /// [`settle`](Self::settle) for the value of `expr` where one value is
    /// expected. In an ordinary formula an array that IF, CHOOSE, or INDEX gives
    /// is its first element there, as Excel calculates it.
    fn settle_operand(&mut self, expr: &Expr, value: Value, mode: Mode) -> Result<Operand> {
        let operand = self.settle(value, mode)?;
        Ok(match operand {
            Operand::Array(array) if mode == Mode::Cell && returns_argument(expr) => {
                Operand::Scalar(array.into_first())
            }
            operand => operand,
        })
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
            expr => self.value_of_leaf(expr),
        }
    }

    /// The value of `expr`, which holds no other expression that is evaluated.
    #[inline(never)]
    fn value_of_leaf(&mut self, expr: &Expr) -> Result<Value> {
        Ok(match expr {
            Expr::Number(number) => Value::Scalar(finite_number(*number)),
            Expr::String(text) => {
                Value::Scalar(self.charge_output(CellValue::String(text.clone()))?)
            }
            Expr::Bool(truth) => Value::Scalar(CellValue::Bool(*truth)),
            Expr::Error(code) => Value::error(code),
            Expr::Name(_) => Value::error("#NAME?"),
            Expr::Missing => Value::Scalar(CellValue::Empty),
            Expr::CellRef(cell) => Reference::between(cell, cell),
            Expr::Range { start, end } => Reference::between(start, end),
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
    fn settle_first(&mut self, operator: &Expr, first: Value, mode: Mode) -> Result<Value> {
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
    fn apply_to_values(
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
        for row in 0..stored_rows {
            for column in 0..columns {
                let value = element(self, row, column).or_else(error_into_value)?;
                let value = match value {
                    CellValue::String(_) => self.charge_output(value)?,
                    value => value,
                };
                array.values_mut()[row * columns + column] = value;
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
        let stored = array.values.len() as u64;
        self.charge_elements(stored)?;
        self.budget.charge_match_work(count - stored)
    }

    /// `value` where a value is expected: a reference gives one cell or the
    /// array of its cells, as `mode` tells, and #VALUE! when it has several
    /// areas or, for one cell, none in the row or column of the formula.
    pub(crate) fn settle(&mut self, value: Value, mode: Mode) -> Result<Operand> {
        let reference = match value {
            Value::Scalar(value) => return Ok(Operand::Scalar(value)),
            Value::Array(array) => return Ok(Operand::Array(array)),
            Value::Reference(reference) => reference,
        };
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
        let mut read = |evaluator: &mut Self, col: u32, row: u32| -> Result<()> {
            let value = evaluator.resolve_cell(&sheet, col, row, RANGE_CELL_FRAME_WEIGHT)?;
            let offset = (row - area.min_row) as usize * width + (col - area.min_col) as usize;
            array.values_mut()[offset] = element(value);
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
            return Ok(Value::error("#NAME?"));
        };
        if let ArrayBody::Lazy(body) = builtin.array_body {
            self.enter_native(LAZY_FRAME_WEIGHT)?;
            let result = body(args, self, mode);
            self.leave_native(LAZY_FRAME_WEIGHT);
            return result.or_else(|error| error_into_value(error).map(Value::Scalar));
        }
        let call = self.eval_arguments(&builtin, args, mode)?;
        self.finish_call(&builtin, call, mode)
    }

    /// The result of `call` of `builtin`.
    #[inline(never)]
    fn finish_call(&mut self, builtin: &Builtin, call: EvaluatedCall, mode: Mode) -> Result<Value> {
        if call.is_rejected {
            return Ok(Value::error("#VALUE!"));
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
            ..
        } = call;
        let (positions, operands): (Vec<usize>, Vec<Operand>) = spread.into_iter().unzip();
        self.fill_array(&operands, |evaluator, row, column| {
            for (&position, operand) in positions.iter().zip(&operands) {
                let value = operand.get(row, column).cloned();
                arguments[position] = literal(value.unwrap_or_else(not_available));
            }
            let value = evaluator.call_evaluated(builtin, &arguments, mode)?;
            evaluator.settle(value, mode).map(Operand::into_first)
        })
    }

    /// Evaluates the arguments of `builtin` from left to right, each as its
    /// parameter takes it.
    fn eval_arguments(
        &mut self,
        builtin: &Builtin,
        args: &[Expr],
        mode: Mode,
    ) -> Result<EvaluatedCall> {
        let mut call = EvaluatedCall {
            arguments: ReleaseOnDrop(Vec::with_capacity(args.len())),
            spread: Vec::new(),
            is_rejected: false,
        };
        for (index, arg) in args.iter().enumerate() {
            let parameter = builtin.parameters.get(index);
            let value = self.eval_value(arg, parameter.mode(mode))?;
            self.add_argument(&mut call, builtin, (index, arg), value, mode)?;
        }
        Ok(call)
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
                call.is_rejected = true;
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
            Unions::Values => self.used_values(&reference),
            Unions::Error(code) => Ok(Expr::Error(code.to_string())),
            Unions::Unknown => Ok(Expr::Error("#VALUE!".to_string())),
        }
    }

    /// The values in the areas of `reference`, one after the other: an array
    /// without the blank cells, or a blank cell when there are no others.
    fn used_values(&mut self, reference: &Reference) -> Result<Expr> {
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
            *slot = std::mem::take(value);
        }
        self.whole(Value::Array(result))
    }

    /// The argument that hands `value` over as a whole.
    fn whole(&mut self, value: Value) -> Result<Expr> {
        Ok(match value {
            Value::Scalar(value) => literal(value),
            Value::Array(array) => Expr::Array(ArrayConstant::of(array)),
            Value::Reference(reference) => reference.to_expr()?,
        })
    }
}

/// Whether `expr` is a call of IF, CHOOSE, or INDEX, also in parentheses.
fn returns_argument(expr: &Expr) -> bool {
    is_call_of(expr, &["CHOOSE", "IF", "INDEX"])
}

fn is_used(value: &CellValue) -> bool {
    !matches!(value, CellValue::Empty)
}

/// Whether Excel's result of every part of `expr` is known, so that the array
/// calculation may take the place of a stored result. `mode` is the one of the
/// formula.
///
/// Known are the operators and functions with arrays in the places that their
/// [`Parameter`]s name. Not known are, besides names, calls of expressions, and
/// unknown functions, the combinations that this function tests for.
pub(crate) fn is_measured(expr: &Expr, mode: Mode) -> bool {
    let mut stack = vec![(expr, mode)];
    while let Some((expr, mode)) = stack.pop() {
        match expr {
            Expr::Function { name, args } => {
                let name = &*functions::plain_name(name);
                let Some(builtin) = functions::builtin(name) else {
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
                    stack.push((arg, parameter.mode(mode)));
                }
            }
            Expr::Name(_) | Expr::Call { .. } => return false,
            Expr::CellRef(cell) if !is_on_grid(cell) => return false,
            Expr::Range { start, end } if !is_on_grid(start) || !is_on_grid(end) => return false,
            Expr::ReferenceOp { op, left, right } => {
                if *op == ReferenceOperator::Intersection && names_several_sheets(expr) {
                    return false;
                }
                stack.push((left, mode));
                stack.push((right, mode));
            }
            Expr::BinaryOp { left, right, .. } => {
                stack.push((left, mode));
                stack.push((right, mode));
            }
            Expr::UnaryOp { operand, .. } | Expr::Paren(operand) => stack.push((operand, mode)),
            _ => {}
        }
    }
    true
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
        Parameter::NoReference => mode != Mode::Cell || !returns_constants(),
        Parameter::Stops if matches!(name, "IFERROR" | "IFNA") => {
            mode != Mode::Argument || !returns_constants()
        }
        // An array of references, of which SUM reads each one on its own.
        Parameter::Cells if mode == Mode::Cells => {
            !(is_call_of(arg, &["INDEX"]) && returns_array())
        }
        // Only N and T over some functions were measured.
        Parameter::Element | Parameter::Selector if is_call_of(arg, &["N", "T"]) => {
            gives_spread(arg)
                || matches!(arg, Expr::Function { args, .. }
                    if !matches!(args.first(), Some(Expr::Function { .. })))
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
    let is_wrapped = matches!(expr, Expr::Paren(_) | Expr::Function { .. });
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
            Expr::BinaryOp { left, right, .. } | Expr::ReferenceOp { left, right, .. } => {
                stack.push(left);
                stack.push(right);
            }
            Expr::UnaryOp { operand, .. } | Expr::Paren(operand) => stack.push(operand),
            _ => {}
        }
    }
    false
}

/// Whether `expr` itself stands for more than one value.
fn is_several_values(expr: &Expr) -> bool {
    matches!(
        expr,
        Expr::Array(_) | Expr::Range { .. } | Expr::ReferenceOp { .. }
    )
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
fn is_branch(expr: &Expr) -> bool {
    is_call_of(expr, &["CHOOSE", "IF", "IFS", "SWITCH"])
}

/// Whether `expr` can give a reference, or is an error value in its place.
fn gives_reference(mut expr: &Expr) -> bool {
    while let Expr::Paren(inner) = expr {
        expr = inner;
    }
    match expr {
        Expr::CellRef(_) | Expr::Range { .. } | Expr::ReferenceOp { .. } | Expr::Error(_) => true,
        expr => is_branch(expr) || is_call_of(expr, &["INDEX"]),
    }
}

/// Whether an array that `arg` gives is spread by a parameter that otherwise
/// takes one element of it: a call of N or T over one of IF, CHOOSE, or INDEX,
/// as in `INDEX(A1:A9,N(IF(1,{1,3})))`.
fn gives_spread(arg: &Expr) -> bool {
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
