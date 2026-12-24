//! The cells that a function call reads for its arguments, as far as the
//! formula tells them before anything is calculated.

use crate::formula::ast::{CellReference, Expr, ReferenceOperator, UnaryOperator};
use crate::formula::eval::{range_area, CellArea};
use crate::formula::filled_cells::intersection;
use crate::formula::functions::lookup::{index_arguments, indexes_range, selected_positions};
use crate::formula::functions::reference::moved_lines;
use crate::formula::functions::{
    range_parameter, resized_area, strip_function_prefix, value_area, RangeParameter,
};
use crate::utils::constants::{MAX_COLUMNS, MAX_ROWS};

/// One thing that a function call reads.
pub(crate) enum ArgumentRead<'e> {
    /// The value of an expression.
    Value(&'e Expr),
    /// Cells on the sheet of a reference.
    Cells {
        origin: &'e CellReference,
        area: CellArea,
        /// Whether the function reads all of the cells. Otherwise the values
        /// of other cells decide which ones it reads.
        certain: bool,
    },
}

/// Pushes on `stack` what the function `name` (uppercase) reads for `args`
/// when it is called, the first thing on top.
///
/// The cells of an INDEX call over a range are those that it selects, and so are
/// those of an OFFSET call with constant numbers. An OFFSET call with others and
/// INDIRECT read cells that are found when they are read. ROW,
/// COLUMN, ROWS, COLUMNS, and the functions that tell about a reference or its
/// formulas read no cell of a reference, and the last range of SUMIF and
/// AVERAGEIF has the shape of the first one.
///
/// A row or column number of INDEX that is no constant can select any row or
/// column. It is taken to select one: when it is 0 and selects them all, SUMIF,
/// AVERAGEIF, and LOOKUP may read cells that are not listed. So they may when
/// the range that gives the shape is calculated in another way.
pub(crate) fn push_argument_reads<'e>(
    name: &str,
    args: &'e [Expr],
    stack: &mut Vec<ArgumentRead<'e>>,
) {
    let name = strip_function_prefix(name);
    let first = stack.len();
    match (name, args) {
        (
            "AREAS" | "COLUMN" | "COLUMNS" | "FORMULATEXT" | "ISFORMULA" | "ISREF" | "ROW" | "ROWS"
            | "SHEET" | "SHEETS",
            [arg],
        ) => {
            push_position(arg, stack);
        }
        ("OFFSET", [reference, numbers @ ..]) if is_offset_call(args) => {
            push_position(reference, stack);
            stack.extend(numbers.iter().map(ArgumentRead::Value));
            let selection = Selection::of_offset(args).flatten();
            stack.extend(selection.map(|selection| selection.read(selection.cells())));
        }
        ("LOOKUP", [lookup, keys, results]) => {
            push_lookup_reads(lookup, keys, results, stack);
        }
        ("AVERAGEIF" | "SUMIF", [range, criterion, values]) => {
            push_conditional_reads(range, criterion, values, stack);
        }
        _ if args.iter().any(|arg| index_arguments(arg).is_some()) => {
            for (index, arg) in args.iter().enumerate() {
                match range_parameter(name, index) {
                    Some(kind) if kind != RangeParameter::Position => push_range(arg, stack),
                    _ => stack.push(ArgumentRead::Value(arg)),
                }
            }
        }
        _ => {
            stack.extend(args.iter().rev().map(ArgumentRead::Value));
            return;
        }
    }
    stack[first..].reverse();
}

/// The arguments of the OFFSET call `expr`, or `None` for any other expression.
fn offset_arguments(expr: &Expr) -> Option<&[Expr]> {
    match expr {
        Expr::Function { name, args } => {
            (strip_function_prefix(name) == "OFFSET" && is_offset_call(args)).then_some(args)
        }
        _ => None,
    }
}

fn is_offset_call(args: &[Expr]) -> bool {
    (3..=5).contains(&args.len())
}

/// Pushes what finding the position of `arg` reads, when no cell of it is read.
fn push_position<'e>(arg: &'e Expr, reads: &mut Vec<ArgumentRead<'e>>) {
    let mut stack = vec![arg];
    while let Some(arg) = stack.pop() {
        let arg = unwrapped(arg);
        if let Some(args) = offset_arguments(arg) {
            reads.extend(args[1..].iter().map(ArgumentRead::Value));
            stack.push(&args[0]);
        } else if let Expr::ReferenceOp { left, right, .. } = arg {
            stack.extend([&**right, &**left]);
        } else if Selection::of_index(arg).is_some() || Selection::of_reference(arg).is_some() {
            push_index_numbers(arg, reads);
        } else if let Some(args) = index_arguments(arg) {
            reads.extend(args[1..].iter().map(ArgumentRead::Value));
            stack.push(&args[0]);
        } else {
            reads.push(ArgumentRead::Value(arg));
        }
    }
}

/// Pushes on `stack` what the operator `op` between references reads.
///
/// The cells of a range between calculated references are only those that the
/// formula tells: the range that holds every cell which its ends may be. An
/// end that is no reference and no such call of INDEX or OFFSET is read as a
/// value, and the cells between are found when they are read. An intersection
/// reads the shared cells only. When the formula does not tell them, they are found
/// when they are read as well.
pub(crate) fn push_reference_reads<'e>(
    op: ReferenceOperator,
    left: &'e Expr,
    right: &'e Expr,
    stack: &mut Vec<ArgumentRead<'e>>,
) {
    let first = stack.len();
    match (
        op,
        Selection::of(unwrapped(left)),
        Selection::of(unwrapped(right)),
    ) {
        (ReferenceOperator::Range, Some(start), Some(end)) => {
            push_index_numbers(unwrapped(left), stack);
            push_index_numbers(unwrapped(right), stack);
            let (start_cells, end_cells) = (start.cells(), end.cells());
            stack.push(ArgumentRead::Cells {
                origin: start.origin,
                area: CellArea {
                    min_col: start_cells.min_col.min(end_cells.min_col),
                    min_row: start_cells.min_row.min(end_cells.min_row),
                    max_col: start_cells.max_col.max(end_cells.max_col),
                    max_row: start_cells.max_row.max(end_cells.max_row),
                },
                certain: start.is_constant && end.is_constant,
            });
        }
        (ReferenceOperator::Intersection, Some(start), Some(end)) => {
            push_position(left, stack);
            push_position(right, stack);
            let shared = intersection(start.cells(), end.cells());
            let certain = start.is_constant && end.is_constant;
            // One of them may name the sheet of the formula, and the other one no sheet.
            let is_one_sheet = start.origin.sheet == end.origin.sheet;
            let origins = [Some(start.origin), (!is_one_sheet).then_some(end.origin)];
            for origin in origins.into_iter().flatten() {
                stack.extend(shared.map(|area| ArgumentRead::Cells {
                    origin,
                    area,
                    certain,
                }));
            }
        }
        (ReferenceOperator::Intersection, ..) => {
            push_position(left, stack);
            push_position(right, stack);
        }
        _ => stack.extend([ArgumentRead::Value(left), ArgumentRead::Value(right)]),
    }
    stack[first..].reverse();
}

/// `expr` without the parentheses around it.
pub(crate) fn unwrapped(mut expr: &Expr) -> &Expr {
    while let Expr::Paren(inner) = expr {
        expr = inner;
    }
    expr
}

/// Pushes what a function reads for `arg`, an argument that may be a range.
fn push_range<'e>(arg: &'e Expr, reads: &mut Vec<ArgumentRead<'e>>) {
    let Some(selection) = Selection::of_index(arg) else {
        reads.push(ArgumentRead::Value(arg));
        return;
    };
    push_index_numbers(arg, reads);
    reads.extend(selection.map(|selection| selection.read(selection.cells())));
}

/// Pushes what SUMIF and AVERAGEIF read when they are called with three
/// arguments.
fn push_conditional_reads<'e>(
    range: &'e Expr,
    criterion: &'e Expr,
    values: &'e Expr,
    reads: &mut Vec<ArgumentRead<'e>>,
) {
    push_range(range, reads);
    let shape = match Selection::of_index(range) {
        // The error of the first argument is the result.
        Some(None) => return,
        Some(Some(selection)) => Some(selection),
        None => None,
    };
    reads.push(ArgumentRead::Value(criterion));

    let selected = Selection::of_index(values);
    let (width, height, is_certain) = match (&shape, &selected) {
        (None, None) => {
            reads.extend(match value_area(values, range) {
                Ok(None) => Some(ArgumentRead::Value(values)),
                Ok(Some((origin, area))) => Some(ArgumentRead::Cells {
                    origin,
                    area,
                    certain: true,
                }),
                Err(_) => None,
            });
            return;
        }
        (Some(shape), _) => (shape.cols.count, shape.rows.count, shape.is_constant),
        (None, Some(_)) => {
            let area = match range {
                Expr::Range { start, end } => range_area(start, end),
                _ => None,
            };
            let (width, height) = area.map_or((1, 1), |area| (area.width(), area.height()));
            (width, height, true)
        }
    };
    let place = match selected {
        Some(selection) => {
            push_index_numbers(values, reads);
            selection
        }
        None => match Selection::of_reference(values) {
            Some(selection) => Some(selection),
            None => {
                reads.push(ArgumentRead::Value(values));
                return;
            }
        },
    };
    let Some(mut place) = place else {
        return;
    };
    place.is_constant &= is_certain;
    let area = if place.is_constant {
        // Columns beyond the grid are an error.
        resized_area(place.cells(), width, height).ok()
    } else {
        Some(place.resized_cells(width, height))
    };
    reads.extend(area.map(|area| place.read(area)));
}

/// Pushes what LOOKUP reads when it is called with three arguments. Besides the
/// result vector it may read one cell of those that follow the vector, up to
/// the number of keys.
fn push_lookup_reads<'e>(
    lookup: &'e Expr,
    keys: &'e Expr,
    results: &'e Expr,
    reads: &mut Vec<ArgumentRead<'e>>,
) {
    reads.push(ArgumentRead::Value(lookup));
    push_range(keys, reads);
    push_range(results, reads);
    let (Some(keys), Some(results)) = (Selection::of(keys), Selection::of(results)) else {
        return;
    };
    let count = keys.cols.count.max(keys.rows.count);
    let vector = results.cells();
    let mut following = if results.rows.count == 1 {
        results.resized_cells(count, 1)
    } else if results.cols.count == 1 {
        results.resized_cells(1, count)
    } else {
        return;
    };
    if results.is_constant {
        if results.rows.count == 1 {
            following.min_col = vector.max_col + 1;
        } else {
            following.min_row = vector.max_row + 1;
        }
    }
    if !following.is_empty() {
        reads.push(ArgumentRead::Cells {
            origin: results.origin,
            area: following,
            certain: false,
        });
    }
}

/// Pushes the row and column numbers of `arg`, an INDEX call over a range, and
/// of the INDEX calls nested as its array. Finding the position of `arg`
/// evaluates these and nothing else. Any other `arg` has none.
fn push_index_numbers<'e>(arg: &'e Expr, reads: &mut Vec<ArgumentRead<'e>>) {
    let mut call = index_arguments(arg).filter(|args| indexes_range(args));
    while let Some(args) = call {
        reads.extend(args[1..].iter().map(ArgumentRead::Value));
        call = index_arguments(&args[0]);
    }
}

/// The cells that INDEX calls over a range select.
struct Selection<'e> {
    /// The first reference of the range, which names its sheet.
    origin: &'e CellReference,
    rows: Lines,
    cols: Lines,
    /// Whether all row and column numbers are constants.
    is_constant: bool,
}

impl<'e> Selection<'e> {
    /// What `arg` selects when it is an INDEX call over a range: `Some(None)`
    /// when its constants select nothing, which is an error. `None` for any
    /// other `arg`.
    fn of_index(arg: &'e Expr) -> Option<Option<Self>> {
        let args = index_arguments(arg).filter(|args| indexes_range(args))?;
        let mut calls = vec![args];
        let mut table = &args[0];
        while let Some(inner) = index_arguments(table) {
            calls.push(inner);
            table = &inner[0];
        }
        let selection = Self::of_reference(table)?;
        let mut calls = calls.into_iter().rev();
        Some(calls.try_fold(selection, |selection, args| selection.index(args)))
    }

    /// What OFFSET called with `args` gives when its numbers are constants and so
    /// are those of the calls that its reference is made of: `Some(None)` when it
    /// is an error. `None` for any other `args`.
    fn of_offset(args: &'e [Expr]) -> Option<Option<Self>> {
        let mut calls = vec![args];
        let mut reference = unwrapped(&args[0]);
        while let Some(inner) = offset_arguments(reference) {
            calls.push(inner);
            reference = unwrapped(&inner[0]);
        }
        let mut selection = match Self::of_index(reference) {
            Some(selection) => selection,
            None => Some(Self::of_reference(reference)?),
        };
        for args in calls.into_iter().rev() {
            let mut numbers = [None; 4];
            for (index, (number, arg)) in numbers.iter_mut().zip(&args[1..]).enumerate() {
                if index < 2 || !matches!(arg, Expr::Missing) {
                    *number = Some(constant(arg)?);
                }
            }
            if selection.as_ref().is_some_and(|place| !place.is_constant) {
                return None;
            }
            let [rows, cols, height, width] = numbers;
            selection = selection.and_then(|mut place| {
                place.rows = place.rows.moved(rows, height, MAX_ROWS)?;
                place.cols = place.cols.moved(cols, width, MAX_COLUMNS)?;
                Some(place)
            });
        }
        Some(selection)
    }

    /// The cells of `arg` when it is a reference, or an INDEX or OFFSET call that
    /// selects some.
    fn of(arg: &'e Expr) -> Option<Self> {
        if let Some(selection) = Self::of_index(arg) {
            return selection;
        }
        match offset_arguments(arg) {
            Some(args) => Self::of_offset(args)?,
            None => Self::of_reference(arg),
        }
    }

    /// The whole of `arg` when it is a range or a cell on the grid.
    fn of_reference(arg: &'e Expr) -> Option<Self> {
        let (start, end) = match arg {
            Expr::Range { start, end } => (start, end),
            Expr::CellRef(cell) => (cell, cell),
            _ => return None,
        };
        let area = range_area(start, end).filter(|area| area.max_row <= MAX_ROWS)?;
        Some(Self {
            origin: start,
            rows: Lines::whole(area.min_row, area.max_row),
            cols: Lines::whole(area.min_col, area.max_col),
            is_constant: true,
        })
    }

    /// What INDEX called with `args` selects from the cells, or `None` when a
    /// constant lies outside them.
    fn index(mut self, args: &[Expr]) -> Option<Self> {
        let first = constant(&args[1]);
        let second = args.get(2).map(constant);
        self.is_constant &= first.is_some() && second != Some(None);
        // One number counts along a single row. When the height is a guess,
        // the number may count rows after all.
        let is_exact = second.is_some() || self.rows.is_exact();
        let (row, col) = match second {
            Some(second) => (first, second),
            None if self.rows.count == 1 => (Some(1.0), first),
            // One number for a range with several rows and columns is an error.
            None if first.is_some() && is_exact && self.cols.is_exact() && self.cols.count > 1 => {
                return None;
            }
            None => (first, Some(1.0)),
        };
        self.rows = self.rows.select(row, is_exact)?;
        self.cols = self.cols.select(col, is_exact)?;
        Some(self)
    }

    /// Every cell that may be selected.
    fn cells(&self) -> CellArea {
        CellArea {
            min_col: self.cols.first,
            min_row: self.rows.first,
            max_col: self.cols.last,
            max_row: self.rows.last,
        }
    }

    /// Every cell of the shape `width` by `height` whose top-left cell is that
    /// of the selection, wherever the selection is. Cells beyond the grid are
    /// left out.
    fn resized_cells(&self, width: u64, height: u64) -> CellArea {
        CellArea {
            max_col: self.cols.resized_end(width, MAX_COLUMNS),
            max_row: self.rows.resized_end(height, MAX_ROWS),
            ..self.cells()
        }
    }

    /// The read of `area` on the sheet of the selection.
    fn read(&self, area: CellArea) -> ArgumentRead<'e> {
        ArgumentRead::Cells {
            origin: self.origin,
            area,
            certain: self.is_constant,
        }
    }
}

/// The rows or the columns of a [`Selection`]: `count` adjacent ones among
/// those from `first` to `last`.
#[derive(Clone, Copy)]
struct Lines {
    first: u32,
    last: u32,
    count: u64,
}

impl Lines {
    fn whole(first: u32, last: u32) -> Self {
        Self {
            first,
            last,
            count: u64::from(last - first) + 1,
        }
    }

    /// What OFFSET gives for these lines; see [`moved_lines`].
    fn moved(self, distance: Option<f64>, size: Option<f64>, limit: u32) -> Option<Self> {
        let (first, last) = moved_lines(self.first, self.last, distance, size, limit)?;
        Some(Self::whole(first, last))
    }

    /// Whether the selection is known to hold every row or column in question.
    fn is_exact(self) -> bool {
        self.count == Self::whole(self.first, self.last).count
    }

    /// What `number` selects, or `None` when it lies outside. A `number` that is
    /// not known selects one row or column. The selection is narrowed only when
    /// `is_exact` tells that the number counts these rows or columns.
    fn select(self, number: Option<f64>, is_exact: bool) -> Option<Self> {
        match number {
            Some(number) if is_exact && self.is_exact() => {
                let (first, last) = selected_positions(number, self.first, self.count)?;
                Some(Self::whole(first, last))
            }
            Some(number) if number.trunc() == 0.0 => Some(self),
            _ => Some(Self { count: 1, ..self }),
        }
    }

    /// The last row or column of `size` ones that start where the selection
    /// may start, at most `limit`.
    fn resized_end(self, size: u64, limit: u32) -> u32 {
        let last = u64::from(self.last) + 1 - self.count + size.saturating_sub(1);
        u32::try_from(last).map_or(limit, |last| last.min(limit))
    }
}

/// The number that `expr` stands for when it is a literal, with signs and
/// parentheses around it, or an omitted argument.
pub(crate) fn constant(mut expr: &Expr) -> Option<f64> {
    let mut sign = 1.0;
    loop {
        expr = match expr {
            Expr::Number(number) => return Some(number * sign),
            Expr::Bool(value) => return Some(f64::from(u8::from(*value)) * sign),
            Expr::Missing => return Some(0.0),
            Expr::Paren(inner) => inner,
            Expr::UnaryOp {
                op: UnaryOperator::Pos,
                operand,
            } => operand,
            Expr::UnaryOp {
                op: UnaryOperator::Neg,
                operand,
            } => {
                sign = -sign;
                operand
            }
            _ => return None,
        };
    }
}
