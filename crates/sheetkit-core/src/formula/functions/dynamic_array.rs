//! Functions that give arrays of any size: FILTER, SORT, XLOOKUP, and others.
//!
//! They evaluate their arguments themselves. The arguments that they read as
//! a whole are calculated as arrays also in an ordinary formula; those that take
//! one value are not, whatever is around the function.

use std::cmp::Ordering;
use std::collections::HashSet;
use std::ops::Range;

use crate::cell::CellValue;
use crate::error::{Error, Result};
use crate::formula::ast::Expr;
use crate::formula::eval::{
    blank_as_zero, coerce_to_bool, coerce_to_string, compare_keys, finite_number,
    range_allocation_error, CellArea, Evaluator, EMPTY_CELL,
};
use crate::formula::functions::conversion::snapped_floor;
use crate::formula::functions::math::{fn_rand, fn_randbetween};
use crate::formula::functions::table::{gives_array, Builtin, Parameter, Unions, ValueFn};
use crate::formula::functions::{
    check_arg_count, error_code, is_text, wildcard_match_with_prepaid,
};
use crate::formula::value::{
    argument_mode, gives_spread, ArrayValue, Mode, Operand, Reference, Value, MAX_ARRAY_ELEMENTS,
};
use crate::utils::constants::{MAX_COLUMNS, MAX_ROWS};

/// The function `name` of this family, given in uppercase and without a
/// prefix.
pub(super) fn lookup(name: &str) -> Option<Builtin> {
    use Parameter::{Array, ArrayTable, Element, Passes, Reference, Selector, Value};
    Some(match name {
        "CHOOSECOLS" => {
            evaluates(choosecols_value, &[Array], &[Passes]).unions(Unions::Error("#REF!"))
        }
        "CHOOSEROWS" => {
            evaluates(chooserows_value, &[Array], &[Passes]).unions(Unions::Error("#REF!"))
        }
        "DROP" => evaluates(drop_value, &[Array, Element, Element], &[]),
        "EXPAND" => evaluates(expand_value, &[Array, Element, Element, Passes], &[]),
        "FILTER" => {
            evaluates(filter_value, &[Array, Array, Passes], &[]).unions(Unions::Error("#REF!"))
        }
        "HSTACK" => evaluates(hstack_value, &[], &[Array]).unions(Unions::Areas),
        "RANDARRAY" => evaluates(randarray_value, &[], &[Element]),
        "SEQUENCE" => evaluates(sequence_value, &[], &[Element]),
        "SORT" => evaluates(sort_value, &[Array, Array, Array, Element], &[]),
        "SORTBY" => evaluates(sortby_value, &[Array], &[Array, Element]),
        "TAKE" => evaluates(take_value, &[Array, Element, Element], &[]),
        "TOCOL" => evaluates(tocol_value, &[Array, Element, Element], &[]).unions(Unions::Areas),
        "TOROW" => evaluates(torow_value, &[Array, Element, Element], &[]).unions(Unions::Areas),
        "TRIMRANGE" => evaluates(trimrange_value, &[Reference, Passes, Passes], &[]),
        "UNIQUE" => evaluates(unique_value, &[Array, Element, Element], &[]),
        "VSTACK" => evaluates(vstack_value, &[], &[Array]).unions(Unions::Areas),
        "WRAPCOLS" => evaluates(wrapcols_value, &[Array, Element, Element], &[]),
        "WRAPROWS" => evaluates(wraprows_value, &[Array, Element, Element], &[]),
        "XLOOKUP" => evaluates(
            xlookup_value,
            &[Element, ArrayTable, ArrayTable, Passes, Selector, Selector],
            &[],
        ),
        "XMATCH" => evaluates(xmatch_value, &[Value, ArrayTable, Value, Value], &[]),
        _ => return None,
    })
}

/// A function that gives an array or a reference and evaluates its arguments.
/// The parameters tell which formulas are known to give what Excel gives.
const fn evaluates(
    body: ValueFn,
    first: &'static [Parameter],
    rest: &'static [Parameter],
) -> Builtin {
    gives_array(body, first, rest).lazy(body)
}

/// The failure that becomes the error value `code`.
fn failure(code: &str) -> Error {
    Error::FormulaError(code.to_string())
}

fn value_error() -> Error {
    failure("#VALUE!")
}

/// The failure of a result without elements.
fn no_elements() -> Error {
    failure("#CALC!")
}

fn not_available() -> CellValue {
    CellValue::Error("#N/A".to_string())
}

// -- Arguments --

/// `value`, or a failure when it is an error value.
fn checked(value: CellValue) -> Result<CellValue> {
    match error_code(&value) {
        Some(code) => Err(failure(code)),
        None => Ok(value),
    }
}

/// The argument at `index`, unless it is left out or empty between commas.
fn given(args: &[Expr], index: usize) -> Option<&Expr> {
    args.get(index).filter(|arg| !matches!(arg, Expr::Missing))
}

/// The value of `arg`, which the function takes as a whole: an array, a value
/// that is no error, or a reference.
#[inline(never)]
fn whole(arg: &Expr, ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    if matches!(arg, Expr::Missing) {
        return Err(value_error());
    }
    match ctx.eval_value(arg, mode.of_array())? {
        Value::Scalar(value) => checked(value).map(Value::Scalar),
        Value::Lambda(_) => Err(ctx.cannot_calculate("an array of functions")),
        value => Ok(value),
    }
}

/// The elements of `value`. A reference to several areas gives the error value
/// `union`.
fn elements(value: Value, union: &str, ctx: &mut Evaluator) -> Result<ArrayValue> {
    if matches!(&value, Value::Reference(reference) if reference.only_area().is_none()) {
        return Err(failure(union));
    }
    match ctx.settle(value, Mode::Formula)? {
        Operand::Array(array) => Ok(array),
        Operand::Scalar(value) => ctx.single_element(value),
    }
}

/// The elements of the argument `arg`, where a reference to several areas gives
/// the error value `union`.
fn array_arg(arg: &Expr, union: &str, ctx: &mut Evaluator, mode: Mode) -> Result<ArrayValue> {
    let value = whole(arg, ctx, mode)?;
    elements(value, union, ctx)
}

/// The elements of the argument `arg`, whose error value is the result when it is
/// the only element.
fn checked_array_arg(arg: &Expr, ctx: &mut Evaluator, mode: Mode) -> Result<ArrayValue> {
    let array = array_arg(arg, "#VALUE!", ctx, mode)?;
    if array.rows() == 1 && array.columns() == 1 {
        checked(array.get(0, 0).clone())?;
    }
    Ok(array)
}

/// What a function does with an array in the place of one value.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Arrays {
    /// It is calculated for every element in an array formula over several
    /// cells and for an array that N or T gives. Otherwise the first one counts.
    Spread,
    /// The same, but the effect of N and T is not known.
    SpreadOverCells,
    /// Only the use of the first element is known.
    First,
}

/// Arguments that take one value each. One that is left out or empty between
/// commas is `None`.
struct Options {
    values: Vec<Option<Operand>>,
    /// Whether the function is calculated for every element of an array among
    /// them, as an array formula over several cells does.
    spreads: bool,
}

impl Options {
    #[inline(never)]
    fn read(
        args: &[Expr],
        indices: &[usize],
        arrays: Arrays,
        ctx: &mut Evaluator,
        mode: Mode,
    ) -> Result<Self> {
        let mut values = Vec::with_capacity(indices.len());
        for &index in indices {
            values.push(match given(args, index) {
                Some(arg) => {
                    let mode_of_value = argument_mode(Parameter::Element, arg, mode);
                    Some(match ctx.eval_operand(arg, mode_of_value)? {
                        Operand::Array(array) => {
                            let over_cells = mode == Mode::Cells;
                            if !over_cells && !gives_spread(arg) {
                                Operand::Scalar(array.into_first())
                            } else if arrays == Arrays::Spread
                                || over_cells && arrays == Arrays::SpreadOverCells
                            {
                                Operand::Array(array)
                            } else {
                                return Err(
                                    ctx.cannot_calculate("an array in the place of one value")
                                );
                            }
                        }
                        operand => operand,
                    })
                }
                None => None,
            });
        }
        let spreads = values
            .iter()
            .any(|value| matches!(value, Some(Operand::Array(_))));
        Ok(Self { values, spreads })
    }

    /// Stores every row of the arrays, so that [`apply`](Self::apply) calculates the rows
    /// with the same values as well, which have random numbers of their own.
    fn write_out(&mut self, ctx: &mut Evaluator) -> Result<()> {
        for value in self.values.iter_mut().flatten() {
            if let Operand::Array(array) = value {
                let mut rows = ctx.new_array(array.rows(), array.rows(), array.columns())?;
                rows.extend(array.iter().cloned())?;
                *array = rows.finish()?;
            }
        }
        Ok(())
    }

    /// The result of `body` for the values, or an array with its first element
    /// for each element of the arrays.
    fn apply(
        self,
        ctx: &mut Evaluator,
        mut body: impl FnMut(&mut Evaluator, &[Option<CellValue>]) -> Result<Value>,
    ) -> Result<Value> {
        if !self.spreads {
            let values: Vec<_> = self
                .values
                .into_iter()
                .map(|value| value.map(Operand::into_first))
                .collect();
            return body(ctx, &values);
        }
        let is_given: Vec<bool> = self.values.iter().map(Option::is_some).collect();
        let operands: Vec<Operand> = self.values.into_iter().flatten().collect();
        ctx.fill_array(&operands, |ctx, row, column| {
            let mut given = operands.iter();
            let values: Vec<_> = is_given
                .iter()
                .map(|is_given| is_given.then(|| given.next()).flatten())
                .map(|operand| {
                    let value = operand?.get(row, column).cloned();
                    Some(value.unwrap_or_else(not_available))
                })
                .collect();
            match body(ctx, &values)? {
                Value::Scalar(value) => Ok(value),
                Value::Array(array) => Ok(array.into_first()),
                Value::Reference(reference) => ctx.read_cell(&reference.areas()[0], 0),
                Value::Lambda(_) => Err(value_error()),
            }
        })
    }
}

/// The number at `index` of `values`, or `default` when it is left out.
fn number_or(
    values: &[Option<CellValue>],
    index: usize,
    default: f64,
    ctx: &Evaluator,
) -> Result<f64> {
    match values.get(index) {
        Some(Some(value)) => ctx.number(value),
        _ => Ok(default),
    }
}

/// Whether the value at `index` of `values` is true; it is not when it is left
/// out.
fn is_true(values: &[Option<CellValue>], index: usize) -> Result<bool> {
    match values.get(index) {
        Some(Some(value)) => coerce_to_bool(value),
        _ => Ok(false),
    }
}

// -- Building results --

/// A copy of `value`, whose text is charged.
fn copied(value: &CellValue, ctx: &Evaluator) -> Result<CellValue> {
    ctx.charge_output(value.clone())
}

/// Fails when a result with `rows` rows and `columns` columns is larger than a
/// sheet.
fn check_size(rows: usize, columns: usize) -> Result<()> {
    if rows > MAX_ROWS as usize || columns > MAX_COLUMNS as usize {
        return Err(value_error());
    }
    Ok(())
}

/// An array with `total` rows, whose elements `element` gives by row and column.
/// The last one of the first `stored` rows repeats.
fn built<'v>(
    (total, stored, columns): (usize, usize, usize),
    ctx: &mut Evaluator,
    element: impl Fn(usize, usize) -> &'v CellValue,
) -> Result<ArrayValue> {
    let mut result = ctx.new_array(total, stored, columns)?;
    for row in 0..stored {
        for column in 0..columns {
            result.push(copied(element(row, column), ctx)?)?;
        }
    }
    result.finish()
}

/// Positions of rows or columns of an array. The last one stands for all after
/// it, up to `count` of them.
struct Lines {
    positions: Vec<usize>,
    count: usize,
}

impl Lines {
    /// The positions in `range`, of which `stored` differ.
    fn of_range(range: Range<usize>, stored: usize) -> Self {
        let count = range.len();
        let differing = stored.saturating_sub(range.start).clamp(1, count.max(1));
        Self {
            positions: range.take(differing).collect(),
            count,
        }
    }

    /// `positions`, in which each one stands for itself, except that `last` has
    /// `repeats` more after it.
    fn with_repeated(mut positions: Vec<usize>, last: usize, repeats: usize) -> Result<Self> {
        let count = positions.len() + repeats;
        if repeats > 0 && positions.last() != Some(&last) {
            if let Some(place) = positions.iter().position(|&position| position == last) {
                positions
                    .try_reserve(repeats)
                    .map_err(|_| range_allocation_error())?;
                let following = positions.split_off(place);
                positions.extend(std::iter::repeat_n(last, repeats));
                positions.extend(following);
                return Ok(Self { positions, count });
            }
            let count = positions.len();
            return Ok(Self { positions, count });
        }
        Ok(Self { positions, count })
    }
}

/// The elements of `source` in `rows` and `columns`; #CALC! when there are none.
fn picked(
    source: &ArrayValue,
    rows: &Lines,
    columns: &[usize],
    ctx: &mut Evaluator,
) -> Result<Value> {
    if rows.positions.is_empty() || columns.is_empty() {
        return Err(no_elements());
    }
    check_size(rows.count, columns.len())?;
    let shape = (rows.count, rows.positions.len(), columns.len());
    let array = built(shape, ctx, |row, column| {
        match (rows.positions.get(row), columns.get(column)) {
            (Some(&row), Some(&column)) => source.get(row, column),
            _ => &EMPTY_CELL,
        }
    })?;
    Ok(Value::Array(array))
}

/// Every row of `source`.
fn all_rows(source: &ArrayValue) -> Lines {
    Lines::of_range(0..source.rows(), source.stored_rows())
}

// -- Parts of an array --

/// Which of `length` lines TAKE or DROP keeps for the number `count`, which
/// counts from the end when it is negative.
type Kept = fn(count: Option<f64>, length: usize) -> Result<Range<usize>>;

fn taken(count: Option<f64>, length: usize) -> Result<Range<usize>> {
    let Some(count) = count.map(f64::trunc) else {
        return Ok(0..length);
    };
    let kept = (count.abs() as usize).min(length);
    if kept == 0 {
        return Err(no_elements());
    }
    Ok(if count < 0.0 {
        length - kept..length
    } else {
        0..kept
    })
}

fn left_after_drop(count: Option<f64>, length: usize) -> Result<Range<usize>> {
    let count = count.unwrap_or(0.0).trunc();
    let dropped = (count.abs() as usize).min(length);
    if dropped == length {
        return Err(no_elements());
    }
    Ok(if count < 0.0 {
        0..length - dropped
    } else {
        dropped..length
    })
}

/// The part of `area` with `rows` and `columns`, which count from its first
/// cell.
fn part_of(area: CellArea, rows: &Range<usize>, columns: &Range<usize>) -> CellArea {
    CellArea {
        min_col: area.min_col + columns.start as u32,
        min_row: area.min_row + rows.start as u32,
        max_col: area.min_col + columns.end.max(1) as u32 - 1,
        max_row: area.min_row + rows.end.max(1) as u32 - 1,
    }
}

/// The rows and columns of `value`, which is no reference to several areas.
fn shape_of(value: &Value) -> (usize, usize) {
    match value {
        Value::Scalar(_) | Value::Lambda(_) => (1, 1),
        Value::Array(array) => (array.rows(), array.columns()),
        Value::Reference(reference) => reference.only_area().map_or((1, 1), |area| {
            (area.area.height() as usize, area.area.width() as usize)
        }),
    }
}

/// The part of `value` with `rows` and `columns`, which are not empty: a
/// reference when it is one.
fn part(
    value: &Value,
    rows: Range<usize>,
    columns: Range<usize>,
    ctx: &mut Evaluator,
) -> Result<Value> {
    match value {
        Value::Scalar(value) => Ok(Value::Scalar(value.clone())),
        Value::Lambda(_) => Err(value_error()),
        Value::Reference(reference) => {
            let area = reference.only_area().ok_or_else(value_error)?;
            let part = part_of(area.area, &rows, &columns);
            Ok(Value::Reference(Reference::single(
                area.sheet.clone(),
                part,
            )))
        }
        Value::Array(array) => {
            let rows = Lines::of_range(rows, array.stored_rows());
            let columns: Vec<usize> = columns.collect();
            picked(array, &rows, &columns, ctx)
        }
    }
}

/// TAKE and DROP.
fn kept_part(
    name: &str,
    args: &[Expr],
    ctx: &mut Evaluator,
    mode: Mode,
    kept: Kept,
) -> Result<Value> {
    check_arg_count(name, args, 2, 3)?;
    let source = whole(&args[0], ctx, mode)?;
    if matches!(&source, Value::Reference(reference) if reference.only_area().is_none()) {
        return Err(value_error());
    }
    let (height, width) = shape_of(&source);
    Options::read(args, &[1, 2], Arrays::First, ctx, mode)?.apply(ctx, |ctx, values| {
        let mut counts = [None, None];
        for (count, value) in counts.iter_mut().zip(values) {
            *count = value.as_ref().map(|value| ctx.number(value)).transpose()?;
        }
        let [rows, columns] = counts;
        part(&source, kept(rows, height)?, kept(columns, width)?, ctx)
    })
}

/// TAKE(array, rows, \[columns\]) - the first rows and columns, or the last ones
/// for a negative number.
fn take_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    kept_part("TAKE", args, ctx, mode, taken)
}

/// DROP(array, rows, \[columns\]) - the array without its first rows and
/// columns, or without the last ones for a negative number.
fn drop_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    kept_part("DROP", args, ctx, mode, left_after_drop)
}

/// The 0-based positions among `length` lines that the arguments `args` name,
/// each a number or a row or column of numbers. A negative number counts from
/// the end.
fn chosen_lines(
    args: &[Expr],
    length: usize,
    ctx: &mut Evaluator,
    mode: Mode,
) -> Result<Vec<usize>> {
    let mut operands = Vec::with_capacity(args.len());
    for arg in args {
        operands.push(match ctx.eval_operand(arg, mode.of_branch())? {
            Operand::Scalar(value) => Operand::Scalar(checked(value)?),
            array => array,
        });
    }
    let mut lines = Vec::new();
    for operand in &operands {
        let (rows, columns) = operand.shape();
        if rows > 1 && columns > 1 {
            return Err(value_error());
        }
        // Each line has at least one element in the result.
        let count = lines.len().saturating_add(rows.max(columns)) as u64;
        ctx.budget.check_array_elements(MAX_ARRAY_ELEMENTS, count)?;
        ctx.charge_elements((rows as u64).saturating_mul(columns as u64))?;
        lines
            .try_reserve(rows.max(columns))
            .map_err(|_| range_allocation_error())?;
        for index in 0..rows.max(columns) {
            let place = if rows > 1 { (index, 0) } else { (0, index) };
            let value = operand.get(place.0, place.1).unwrap_or(&EMPTY_CELL);
            let number = ctx.number(value)?.trunc();
            let line = number.abs() as usize;
            if line == 0 || line > length {
                return Err(value_error());
            }
            lines.push(if number < 0.0 {
                length - line
            } else {
                line - 1
            });
        }
    }
    Ok(lines)
}

/// CHOOSECOLS(array, col_num1, \[col_num2\], ...) - these columns, in this
/// order.
fn choosecols_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    check_arg_count("CHOOSECOLS", args, 2, 255)?;
    let source = array_arg(&args[0], "#REF!", ctx, mode)?;
    let columns = chosen_lines(&args[1..], source.columns(), ctx, mode)?;
    picked(&source, &all_rows(&source), &columns, ctx)
}

/// CHOOSEROWS(array, row_num1, \[row_num2\], ...) - these rows, in this order.
fn chooserows_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    check_arg_count("CHOOSEROWS", args, 2, 255)?;
    let source = array_arg(&args[0], "#REF!", ctx, mode)?;
    let positions = chosen_lines(&args[1..], source.rows(), ctx, mode)?;
    let rows = Lines {
        count: positions.len(),
        positions,
    };
    let columns: Vec<usize> = (0..source.columns()).collect();
    picked(&source, &rows, &columns, ctx)
}

/// Which ends of a range TRIMRANGE cuts, given its number.
fn trimmed_ends(arg: Option<&Expr>, ctx: &mut Evaluator, mode: Mode) -> Result<(bool, bool)> {
    let Some(arg) = arg.filter(|arg| !matches!(arg, Expr::Missing)) else {
        return Ok((true, true));
    };
    let value = ctx.eval_value(arg, mode.of_branch())?;
    if shape_of(&value) != (1, 1) {
        return Err(ctx.cannot_calculate("TRIMRANGE with several numbers for one side"));
    }
    let value = ctx.settle(value, mode)?.into_first();
    let number = ctx.number(&value)?;
    if number == 0.0 {
        Ok((false, false))
    } else if number == 1.0 {
        Ok((true, false))
    } else if number == 2.0 {
        Ok((false, true))
    } else if number == 3.0 {
        Ok((true, true))
    } else {
        Err(value_error())
    }
}

/// TRIMRANGE(range, \[trim_rows\], \[trim_cols\]) - the range without the blank
/// rows and columns at its ends: 1 for the first ones, 2 for the last ones, 3 for
/// both, and 0 for neither. A blank range gives #REF!, unless its rows stay and
/// it has one column or its columns stay as well.
fn trimrange_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    check_arg_count("TRIMRANGE", args, 1, 3)?;
    let source = whole(&args[0], ctx, mode)?;
    let trims_rows = trimmed_ends(args.get(1), ctx, mode)?;
    let trims_columns = trimmed_ends(args.get(2), ctx, mode)?;
    let Value::Reference(reference) = source else {
        return Err(value_error());
    };
    let area = reference.only_area().cloned().ok_or_else(value_error)?;
    let height = area.area.height() as usize;
    let width = area.area.width() as usize;
    let values = elements(Value::Reference(reference), "#VALUE!", ctx)?;
    let mut used: Option<(Range<usize>, Range<usize>)> = None;
    for (row, line) in values.values().chunks_exact(values.columns()).enumerate() {
        for (column, value) in line.iter().enumerate() {
            if matches!(value, CellValue::Empty) {
                continue;
            }
            let (rows, columns) = used.get_or_insert((row..row, column..column));
            rows.end = row + 1;
            columns.start = columns.start.min(column);
            columns.end = columns.end.max(column + 1);
        }
    }
    let Some((rows, columns)) = used else {
        if trims_rows == (false, false) && (width == 1 || trims_columns == (false, false)) {
            return Ok(Value::Reference(Reference::single(area.sheet, area.area)));
        }
        return Err(failure("#REF!"));
    };
    let kept = |used: Range<usize>, length: usize, (first, last): (bool, bool)| {
        let start = if first { used.start } else { 0 };
        let end = if last { used.end } else { length };
        start..end
    };
    let rows = kept(rows, height, trims_rows);
    let columns = kept(columns, width, trims_columns);
    Ok(Value::Reference(Reference::single(
        area.sheet,
        part_of(area.area, &rows, &columns),
    )))
}

// -- Other shapes --

/// EXPAND(array, rows, \[columns\], \[pad_with\]) - the array with more rows and
/// columns, whose elements are `pad_with`, or #N/A when it is left out. An array
/// in its place and a size smaller than the array are #VALUE!.
fn expand_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    check_arg_count("EXPAND", args, 2, 4)?;
    let source = checked_array_arg(&args[0], ctx, mode)?;
    let options = Options::read(args, &[1, 2], Arrays::SpreadOverCells, ctx, mode)?;
    let pad = match args.get(3) {
        Some(arg) => ctx.eval_operand(arg, mode.of_branch())?,
        None => Operand::Scalar(not_available()),
    };
    options.apply(ctx, |ctx, values| {
        let (height, width) = (source.rows(), source.columns());
        let rows = number_or(values, 0, height as f64, ctx)?.trunc();
        let columns = number_or(values, 1, width as f64, ctx)?.trunc();
        let Operand::Scalar(pad) = &pad else {
            return Err(value_error());
        };
        if rows < height as f64 || columns < width as f64 {
            return Err(value_error());
        }
        let (rows, columns) = (rows as usize, columns as usize);
        check_size(rows, columns)?;
        let stored = if rows > height {
            height + 1
        } else {
            source.stored_rows()
        };
        let array = built((rows, stored, columns), ctx, |row, column| {
            if row < height && column < width {
                source.get(row, column)
            } else {
                pad
            }
        })?;
        Ok(Value::Array(array))
    })
}

/// The arrays that the arguments of HSTACK and VSTACK give; each area of a
/// reference is one.
fn stacked_arrays(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Vec<ArrayValue>> {
    let mut arrays = Vec::with_capacity(args.len());
    for arg in args {
        match whole(arg, ctx, mode)? {
            Value::Reference(reference) => {
                for area in reference.areas() {
                    let area = Reference::single(area.sheet.clone(), area.area);
                    arrays.push(elements(Value::Reference(area), "#VALUE!", ctx)?);
                }
            }
            value => arrays.push(elements(value, "#VALUE!", ctx)?),
        }
    }
    Ok(arrays)
}

/// HSTACK(array1, \[array2\], ...) - the arrays side by side, with #N/A below the
/// shorter ones.
fn hstack_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    check_arg_count("HSTACK", args, 1, 255)?;
    let arrays = stacked_arrays(args, ctx, mode)?;
    let rows = arrays.iter().map(ArrayValue::rows).max().unwrap_or(1);
    let mut places = Vec::new();
    for array in &arrays {
        places.extend((0..array.columns()).map(|column| (array, column)));
        check_size(rows, places.len())?;
    }
    let stored = arrays.iter().map(|array| {
        if array.rows() < rows {
            array.rows() + 1
        } else {
            array.stored_rows()
        }
    });
    let shape = (rows, stored.max().unwrap_or(1), places.len());
    let missing = not_available();
    let array = built(shape, ctx, |row, column| match places.get(column) {
        Some((array, column)) if row < array.rows() => array.get(row, *column),
        _ => &missing,
    })?;
    Ok(Value::Array(array))
}

/// VSTACK(array1, \[array2\], ...) - the arrays one below the other, with #N/A
/// beside the narrower ones.
fn vstack_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    check_arg_count("VSTACK", args, 1, 255)?;
    let arrays = stacked_arrays(args, ctx, mode)?;
    let columns = arrays.iter().map(ArrayValue::columns).max().unwrap_or(1);
    let rows = arrays
        .iter()
        .fold(0_usize, |rows, array| rows.saturating_add(array.rows()));
    check_size(rows, columns)?;
    let repeated = arrays
        .last()
        .map_or(0, |array| array.rows() - array.stored_rows());
    let mut result = ctx.new_array(rows, rows - repeated, columns)?;
    let missing = not_available();
    let lines = arrays
        .iter()
        .flat_map(|array| (0..array.rows()).map(move |row| (array, row)));
    for (array, row) in lines.take(rows - repeated) {
        for column in 0..columns {
            let is_inside = column < array.columns();
            let value = if is_inside {
                array.get(row, column)
            } else {
                &missing
            };
            result.push(copied(value, ctx)?)?;
        }
    }
    result.finish().map(Value::Array)
}

/// The values that TOCOL and TOROW put in one line: row by row, or column by
/// column when `scan_by_column` is true, and without blanks when `ignore` is 1,
/// error values when it is 2, and both when it is 3.
fn one_line(
    name: &str,
    args: &[Expr],
    ctx: &mut Evaluator,
    mode: Mode,
    is_column: bool,
) -> Result<Value> {
    check_arg_count(name, args, 1, 3)?;
    let sources = stacked_arrays(&args[..1], ctx, mode)?;
    Options::read(args, &[1, 2], Arrays::SpreadOverCells, ctx, mode)?.apply(ctx, |ctx, values| {
        let ignore = number_or(values, 0, 0.0, ctx)?.trunc();
        let by_column = is_true(values, 1)?;
        if !(0.0..=3.0).contains(&ignore) {
            return Err(value_error());
        }
        let (no_blanks, no_errors) = (ignore == 1.0 || ignore == 3.0, ignore >= 2.0);
        let is_kept = |value: &CellValue| match value {
            CellValue::Empty => !no_blanks,
            CellValue::Error(_) => !no_errors,
            _ => true,
        };
        for source in &sources {
            ctx.charge_walk(source)?;
        }
        let kept = || {
            sources
                .iter()
                .flat_map(|source| kept_values(source, by_column, is_kept))
        };
        // One more than fits on a sheet is enough to refuse them.
        let count = kept().take(MAX_ROWS as usize + 1).count();
        if count == 0 {
            return Err(no_elements());
        }
        let (rows, columns) = if is_column { (count, 1) } else { (1, count) };
        check_size(rows, columns)?;
        let mut line = ctx.new_array(rows, rows, columns)?;
        for value in kept() {
            line.push(copied(value, ctx)?)?;
        }
        line.finish().map(Value::Array)
    })
}

/// The values of `source` for which `is_kept` holds, row by row or column by
/// column.
fn kept_values<'v>(
    source: &'v ArrayValue,
    by_column: bool,
    is_kept: impl Fn(&CellValue) -> bool + Copy + 'v,
) -> impl Iterator<Item = &'v CellValue> {
    let (columns, stored) = (source.columns(), source.stored_rows());
    let last = &source.values()[(stored - 1) * columns..];
    let rows = if last.iter().any(is_kept) {
        source.rows()
    } else {
        stored
    };
    (0..rows * columns)
        .map(move |index| {
            if by_column {
                source.get(index % rows, index / rows)
            } else {
                source.get(index / columns, index % columns)
            }
        })
        .filter(move |value| is_kept(value))
}

/// TOCOL(array, \[ignore\], \[scan_by_column\]) - the values in one column; see
/// [`one_line`].
fn tocol_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    one_line("TOCOL", args, ctx, mode, true)
}

/// TOROW(array, \[ignore\], \[scan_by_column\]) - the values in one row; see
/// [`one_line`].
fn torow_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    one_line("TOROW", args, ctx, mode, false)
}

/// WRAPROWS and WRAPCOLS: the values of one row or column in lines of
/// `wrap_count` values. The rest of the last line is `pad_with`, or #N/A. One
/// blank value alone is #VALUE!.
fn wrapped(
    name: &str,
    args: &[Expr],
    ctx: &mut Evaluator,
    mode: Mode,
    in_rows: bool,
) -> Result<Value> {
    check_arg_count(name, args, 2, 3)?;
    let source = checked_array_arg(&args[0], ctx, mode)?;
    Options::read(args, &[1, 2], Arrays::SpreadOverCells, ctx, mode)?.apply(ctx, |ctx, values| {
        let line = Line::of(&source).ok_or_else(value_error)?;
        if line.len == 1 && matches!(line.get(0), CellValue::Empty) {
            return Err(value_error());
        }
        let wrap = number_or(values, 0, 0.0, ctx)?.trunc();
        if wrap < 1.0 {
            return Err(failure("#NUM!"));
        }
        let wrap = (wrap as usize).min(line.len);
        if line.len == 1 {
            return Ok(Value::Scalar(line.get(0).clone()));
        }
        let pad = values
            .get(1)
            .cloned()
            .flatten()
            .unwrap_or_else(not_available);
        let lines = line.len.div_ceil(wrap);
        let (rows, columns) = if in_rows {
            (lines, wrap)
        } else {
            (wrap, lines)
        };
        check_size(rows, columns)?;
        let array = built((rows, rows, columns), ctx, |row, column| {
            let index = if in_rows {
                row * wrap + column
            } else {
                column * wrap + row
            };
            if index < line.len {
                line.get(index)
            } else {
                &pad
            }
        })?;
        Ok(Value::Array(array))
    })
}

/// WRAPCOLS(vector, wrap_count, \[pad_with\]) - the values in columns; see
/// [`wrapped`].
fn wrapcols_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    wrapped("WRAPCOLS", args, ctx, mode, false)
}

/// WRAPROWS(vector, wrap_count, \[pad_with\]) - the values in rows; see
/// [`wrapped`].
fn wraprows_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    wrapped("WRAPROWS", args, ctx, mode, true)
}

// -- Generated arrays --

/// The size of a generated array, whose rows and columns are the first two of
/// `values`, or 1. A negative number is #VALUE! and 0 is #CALC!.
fn generated_size(rows: f64, columns: f64) -> Result<(usize, usize)> {
    let (rows, columns) = (snapped_floor(rows), snapped_floor(columns));
    if rows < 0.0 || columns < 0.0 {
        return Err(value_error());
    }
    if rows == 0.0 || columns == 0.0 {
        return Err(no_elements());
    }
    let (rows, columns) = (rows as usize, columns as usize);
    check_size(rows, columns)?;
    Ok((rows, columns))
}

/// SEQUENCE(rows, \[columns\], \[start\], \[step\]) - numbers that begin with
/// `start` and grow by `step` along the rows; every argument is 1 when it is left
/// out. Each number is the sum of the last one and the step, as in Excel.
fn sequence_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    check_arg_count("SEQUENCE", args, 1, 4)?;
    Options::read(args, &[0, 1, 2, 3], Arrays::Spread, ctx, mode)?.apply(ctx, |ctx, values| {
        let mut numbers = [1.0; 4];
        for (index, number) in numbers.iter_mut().enumerate() {
            *number = number_or(values, index, 1.0, ctx)?;
        }
        let [rows, columns, mut next, step] = numbers;
        let (rows, columns) = generated_size(rows, columns)?;
        let mut array = ctx.new_array(rows, rows, columns)?;
        for _ in 0..rows * columns {
            array.push(finite_number(next))?;
            next += step;
        }
        array.finish().map(Value::Array)
    })
}

/// RANDARRAY(\[rows\], \[columns\], \[min\], \[max\], \[whole_number\]) - random
/// numbers from `min` to `max`, which are 0 and 1 when they are left out. For
/// whole numbers both must be whole.
fn randarray_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    check_arg_count("RANDARRAY", args, 0, 5)?;
    let mut options = Options::read(args, &[0, 1, 2, 3, 4], Arrays::SpreadOverCells, ctx, mode)?;
    options.write_out(ctx)?;
    options.apply(ctx, |ctx, values| {
        let rows = number_or(values, 0, 1.0, ctx)?;
        let columns = number_or(values, 1, 1.0, ctx)?;
        let min = number_or(values, 2, 0.0, ctx)?;
        let max = number_or(values, 3, 1.0, ctx)?;
        let is_whole = is_true(values, 4)?;
        let (rows, columns) = generated_size(rows, columns)?;
        if min > max || is_whole && (min.fract() != 0.0 || max.fract() != 0.0) {
            return Err(value_error());
        }
        let ends = [Expr::Number(min), Expr::Number(max)];
        let mut array = ctx.new_array(rows, rows, columns)?;
        for _ in 0..rows * columns {
            array.push(if is_whole {
                fn_randbetween(&ends, ctx)?
            } else {
                let random = fn_rand(&[], ctx)?;
                let part = ctx.number(&random)?;
                finite_number(min + part * (max - min))
            })?;
        }
        array.finish().map(Value::Array)
    })
}

// -- Order --

/// The place of the type of `value` in ascending order: numbers, text, logical
/// values, error values, and blanks.
fn type_place(value: &CellValue) -> u8 {
    match value {
        CellValue::Number(_) | CellValue::Date(_) => 0,
        CellValue::String(_) | CellValue::RichString(_) => 1,
        CellValue::Bool(_) => 2,
        CellValue::Error(_) => 3,
        CellValue::Empty | CellValue::Formula { .. } => 4,
    }
}

/// The place of an error value among others, in the order of the numbers that ERROR.TYPE
/// gives. The codes without one of them come last.
fn error_place(value: &CellValue) -> usize {
    const CODES: [&str; 10] = [
        "#NULL!",
        "#DIV/0!",
        "#VALUE!",
        "#REF!",
        "#NAME?",
        "#NUM!",
        "#N/A",
        "#GETTING_DATA",
        "#SPILL!",
        "#CALC!",
    ];
    let code = error_code(value);
    CODES
        .iter()
        .position(|&known| Some(known) == code)
        .unwrap_or(CODES.len())
}

/// The order of two values of any type. Numbers compare by their exact values,
/// text as with `<`, and a blank equals only a blank.
fn order(left: &CellValue, right: &CellValue) -> Ordering {
    let place = type_place(left);
    place.cmp(&type_place(right)).then_with(|| match place {
        0..=2 => compare_keys(left, right),
        3 => (error_place(left), error_code(left)).cmp(&(error_place(right), error_code(right))),
        _ => Ordering::Equal,
    })
}

/// [`order`], charged for the characters of texts.
fn charged_order(left: &CellValue, right: &CellValue, ctx: &Evaluator) -> Result<Ordering> {
    match (left, right) {
        (CellValue::String(left), CellValue::String(right)) => ctx.compare_texts(left, right),
        _ => Ok(order(left, right)),
    }
}

/// The order of two values in a sorted array: blanks are last also in
/// descending order.
fn sorting_order(
    left: &CellValue,
    right: &CellValue,
    descending: bool,
    ctx: &Evaluator,
) -> Result<Ordering> {
    let has_blank = [left, right].iter().any(|value| type_place(value) == 4);
    Ok(match charged_order(left, right, ctx)? {
        order if descending && !has_blank => order.reverse(),
        order => order,
    })
}

/// Sorts the lines with the numbers from 0 to `count`, without it, in the order that
/// `compare` gives for two of them, which charges the comparison of texts. Equal ones
/// keep their order. Charges the comparisons of `keys` values for each line.
///
/// A sort of the standard library cannot end before it is complete, when a limit is
/// reached.
fn sorted_lines(
    count: usize,
    keys: usize,
    ctx: &Evaluator,
    mut compare: impl FnMut(usize, usize) -> Result<Ordering>,
) -> Result<Vec<usize>> {
    let rounds = u64::from(count.checked_ilog2().unwrap_or(0)) + 1;
    let values = (count as u64).saturating_mul(keys as u64);
    ctx.charge_elements(values.saturating_mul(rounds))?;
    let mut lines = positions(count)?;
    let mut merged = Vec::new();
    merged
        .try_reserve_exact(count)
        .map_err(|_| range_allocation_error())?;
    let mut width = 1;
    while width < count {
        merged.clear();
        for pair in lines.chunks(width.saturating_mul(2)) {
            let (mut left, mut right) = pair.split_at(width.min(pair.len()));
            if let (Some(&last), Some(&first)) = (left.last(), right.first()) {
                if compare(last, first)?.is_le() {
                    merged.extend_from_slice(pair);
                    continue;
                }
            }
            while let ([first, others @ ..], [second, later @ ..]) = (left, right) {
                if compare(*first, *second)?.is_le() {
                    merged.push(*first);
                    left = others;
                } else {
                    merged.push(*second);
                    right = later;
                }
            }
            merged.extend_from_slice(left);
            merged.extend_from_slice(right);
        }
        std::mem::swap(&mut lines, &mut merged);
        width = width.saturating_mul(2);
    }
    Ok(lines)
}

/// The first order among `orders` that is not equal.
fn first_difference(orders: impl Iterator<Item = Result<Ordering>>) -> Result<Ordering> {
    for order in orders {
        let order = order?;
        if order.is_ne() {
            return Ok(order);
        }
    }
    Ok(Ordering::Equal)
}

/// The numbers from 0 to `count`, without it.
fn positions(count: usize) -> Result<Vec<usize>> {
    let mut positions = Vec::new();
    positions
        .try_reserve_exact(count)
        .map_err(|_| range_allocation_error())?;
    positions.extend(0..count);
    Ok(positions)
}

/// `source` with its rows, or its columns if `by_column`, in the order that
/// `compare` gives for two of them and `keys` values of each. Equal ones keep their
/// order. The rows from `stored` on equal the one before them.
fn reordered(
    source: &ArrayValue,
    by_column: bool,
    (stored, keys): (usize, usize),
    ctx: &mut Evaluator,
    compare: impl Fn(&Evaluator, usize, usize) -> Result<Ordering>,
) -> Result<Value> {
    if by_column {
        let columns = sorted_lines(source.columns(), keys, ctx, |left, right| {
            compare(ctx, left, right)
        })?;
        return picked(source, &all_rows(source), &columns, ctx);
    }
    let rows = sorted_lines(stored, keys, ctx, |left, right| compare(ctx, left, right))?;
    let repeats = source.rows().saturating_sub(stored);
    let rows = Lines::with_repeated(rows, stored.saturating_sub(1), repeats)?;
    let columns = positions(source.columns())?;
    picked(source, &rows, &columns, ctx)
}

/// Whether the number of a sort order is the one for descending order; 1 and -1
/// are the only ones after [`snapped_floor`].
fn is_descending(number: f64) -> Result<bool> {
    let number = snapped_floor(number);
    if number == 1.0 || number == -1.0 {
        Ok(number < 0.0)
    } else {
        Err(value_error())
    }
}

/// The numbers of the row or column `arg` of an argument of SORT, or 1 when it is
/// left out.
fn sort_numbers(arg: Option<&Expr>, ctx: &mut Evaluator, mode: Mode) -> Result<Vec<f64>> {
    let Some(arg) = arg else {
        return Ok(vec![1.0]);
    };
    let array = array_arg(arg, "#VALUE!", ctx, mode)?;
    let line = Line::of(&array).ok_or_else(value_error)?;
    ctx.charge_elements(line.len as u64)?;
    (0..line.len)
        .map(|index| ctx.number(line.get(index)))
        .collect()
}

/// SORT(array, \[sort_index\], \[sort_order\], \[by_col\]) - the rows, or the
/// columns, sorted by one or several of its columns or rows. There is one order
/// for all of them or one for each.
fn sort_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    check_arg_count("SORT", args, 1, 4)?;
    let source = checked_array_arg(&args[0], ctx, mode)?;
    let indices = sort_numbers(given(args, 1), ctx, mode)?;
    let orders = sort_numbers(given(args, 2), ctx, mode)?;
    Options::read(args, &[3], Arrays::First, ctx, mode)?.apply(ctx, |ctx, values| {
        let by_column = is_true(values, 0)?;
        if orders.len() != 1 && orders.len() != indices.len() {
            return Err(value_error());
        }
        let length = if by_column {
            source.rows()
        } else {
            source.columns()
        };
        // Excel takes no more indices than there are lines, also if some are equal.
        if indices.len() > length {
            return Err(value_error());
        }
        let mut keys: Vec<(usize, bool)> = Vec::with_capacity(indices.len());
        let mut lines = HashSet::new();
        for (index, order) in indices.iter().zip(orders.iter().cycle()) {
            let line = snapped_floor(*index);
            if line < 1.0 || line > length as f64 {
                return Err(value_error());
            }
            let (line, descending) = (line as usize - 1, is_descending(*order)?);
            // The same line decides nothing when it comes again.
            if lines.insert(line) {
                keys.push((line, descending));
            }
        }
        let stored = source.stored_rows();
        let size = (stored, keys.len());
        reordered(&source, by_column, size, ctx, |ctx, left, right| {
            let orders = keys.iter().map(|&(line, descending)| {
                let value = |position: usize| {
                    if by_column {
                        source.get(line, position)
                    } else {
                        source.get(position, line)
                    }
                };
                sorting_order(value(left), value(right), descending, ctx)
            });
            first_difference(orders)
        })
    })
}

/// SORTBY(array, by_array1, \[sort_order1\], ...) - the rows, or the columns,
/// in the order of the values of other arrays. These have one value for each row
/// or for each column; one value alone changes nothing.
fn sortby_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    check_arg_count("SORTBY", args, 2, 255)?;
    let source = checked_array_arg(&args[0], ctx, mode)?;
    let mut keys: Vec<(ArrayValue, bool)> = Vec::new();
    let mut by_column = None;
    for pair in args[1..].chunks(2) {
        let key = checked_array_arg(&pair[0], ctx, mode)?;
        let order = match given(pair, 1) {
            Some(arg) => match ctx.eval_operand(arg, mode.of_element())? {
                Operand::Array(_) if mode == Mode::Cells || gives_spread(arg) => {
                    return Err(ctx.cannot_calculate("SORTBY with several orders for one array"));
                }
                order => order.into_first(),
            },
            None => CellValue::Number(1.0),
        };
        let descending = is_descending(ctx.number(&order)?)?;
        if key.rows() == 1 && key.columns() == 1 {
            continue;
        }
        let is_row = key.rows() == 1 && key.columns() == source.columns();
        let is_column = key.columns() == 1 && key.rows() == source.rows();
        if !(is_row || is_column) || by_column.is_some_and(|by_column| by_column != is_row) {
            return Err(value_error());
        }
        by_column = Some(is_row);
        keys.push((key, descending));
    }
    let by_column = by_column.unwrap_or(false);
    let stored = keys
        .iter()
        .map(|(key, _)| key.stored_rows())
        .fold(source.stored_rows(), usize::max);
    let size = (stored, keys.len());
    reordered(&source, by_column, size, ctx, |ctx, left, right| {
        let orders = keys.iter().map(|(key, descending)| {
            let value = |position: usize| {
                if by_column {
                    key.get(0, position)
                } else {
                    key.get(position, 0)
                }
            };
            sorting_order(value(left), value(right), *descending, ctx)
        });
        first_difference(orders)
    })
}

/// UNIQUE(array, \[by_col\], \[exactly_once\]) - the different rows, or columns,
/// each where it occurs first, or only those that occur once.
fn unique_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    check_arg_count("UNIQUE", args, 1, 3)?;
    let source = checked_array_arg(&args[0], ctx, mode)?;
    Options::read(args, &[1, 2], Arrays::First, ctx, mode)?.apply(ctx, |ctx, values| {
        let by_column = is_true(values, 0)?;
        let exactly_once = is_true(values, 1)?;
        let stored = source.stored_rows();
        let (lines, length) = if by_column {
            (source.columns(), stored)
        } else {
            (stored, source.columns())
        };
        let compare = |left: usize, right: usize| {
            let orders = (0..length).map(|index| {
                let value = |line: usize| {
                    if by_column {
                        source.get(index, line)
                    } else {
                        source.get(line, index)
                    }
                };
                charged_order(value(left), value(right), ctx)
            });
            first_difference(orders)
        };
        let order = sorted_lines(lines, length, ctx, compare)?;
        let is_repeated = |line: usize| !by_column && line + 1 == stored && source.rows() > stored;
        let mut kept = Vec::new();
        // The first one of the lines that equal it, and whether there are others.
        let mut last: Option<(usize, bool)> = None;
        let mut keep = |equal: Option<(usize, bool)>| {
            kept.extend(equal.filter(|(_, comes_again)| !(exactly_once && *comes_again)));
        };
        for line in order {
            if let Some((first, comes_again)) = &mut last {
                if compare(*first, line)?.is_eq() {
                    *comes_again = true;
                    continue;
                }
            }
            keep(last.replace((line, is_repeated(line))));
        }
        keep(last);
        let mut kept: Vec<usize> = kept.into_iter().map(|(line, _)| line).collect();
        kept.sort_unstable();
        if by_column {
            return picked(&source, &all_rows(&source), &kept, ctx);
        }
        let rows = Lines {
            count: kept.len(),
            positions: kept,
        };
        let columns = positions(length)?;
        picked(&source, &rows, &columns, ctx)
    })
}

/// Whether FILTER keeps the line with `value`.
fn is_included(value: &CellValue) -> Result<bool> {
    match error_code(value) {
        Some(code) => Err(failure(code)),
        None => coerce_to_bool(value),
    }
}

/// FILTER(array, include, \[if_empty\]) - the rows, or the columns, for which
/// `include` is true. One value of it counts for all. Without any row the result
/// is `if_empty`, with 0 for a blank, or #CALC! when it is left out.
fn filter_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    check_arg_count("FILTER", args, 2, 3)?;
    let source = array_arg(&args[0], "#REF!", ctx, mode)?;
    let include = array_arg(&args[1], "#REF!", ctx, mode)?;
    let result = included(&source, &include, ctx)?;
    match (result, given(args, 2)) {
        (Some(value), _) => Ok(value),
        (None, None) => Err(no_elements()),
        (None, Some(arg)) => Ok(match ctx.eval_operand(arg, mode.of_branch())? {
            Operand::Scalar(value) => Value::Scalar(blank_as_zero(value)),
            array => array.into(),
        }),
    }
}

/// The lines of `source` that `include` keeps, or `None` when there are none.
fn included(
    source: &ArrayValue,
    include: &ArrayValue,
    ctx: &mut Evaluator,
) -> Result<Option<Value>> {
    let (height, width) = (source.rows(), source.columns());
    let all_columns = positions(width)?;
    if include.rows() == 1 && include.columns() == 1 {
        if !is_included(include.get(0, 0))? {
            return Ok(None);
        }
        return picked(source, &all_rows(source), &all_columns, ctx).map(Some);
    }
    if include.columns() == 1 && include.rows() == height {
        let stored = include.stored_rows().max(source.stored_rows());
        ctx.charge_elements(stored as u64)?;
        let mut rows = Vec::new();
        for row in 0..stored {
            if is_included(include.get(row, 0))? {
                rows.push(row);
            }
        }
        if rows.is_empty() {
            return Ok(None);
        }
        let rows = Lines::with_repeated(rows, stored - 1, height - stored)?;
        return picked(source, &rows, &all_columns, ctx).map(Some);
    }
    if include.rows() == 1 && include.columns() == width {
        ctx.charge_elements(width as u64)?;
        let mut columns = Vec::new();
        for column in 0..width {
            if is_included(include.get(0, column))? {
                columns.push(column);
            }
        }
        if columns.is_empty() {
            return Ok(None);
        }
        return picked(source, &all_rows(source), &columns, ctx).map(Some);
    }
    Err(value_error())
}

// -- Lookups --

/// The values of an array with one row or column.
struct Line<'v> {
    array: &'v ArrayValue,
    is_column: bool,
    len: usize,
    /// How many values are stored; the last one of these repeats.
    stored: usize,
}

impl<'v> Line<'v> {
    /// The values of `array`, or `None` when it has several rows and columns.
    fn of(array: &'v ArrayValue) -> Option<Self> {
        let is_column = array.columns() == 1;
        if !is_column && array.rows() > 1 {
            return None;
        }
        Some(Self {
            array,
            is_column,
            len: array.rows().max(array.columns()),
            stored: array.values().len(),
        })
    }

    /// The value at `index`, which must exist.
    fn get(&self, index: usize) -> &'v CellValue {
        if self.is_column {
            self.array.get(index, 0)
        } else {
            self.array.get(0, index)
        }
    }
}

/// What XMATCH and XLOOKUP accept besides an equal value.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Matching {
    Equal,
    /// The next smaller value.
    Smaller,
    /// The next larger value.
    Larger,
    Wildcard,
}

/// How XMATCH and XLOOKUP search.
#[derive(Clone, Copy)]
struct Search {
    matching: Matching,
    is_binary: bool,
    /// From the last value on, or by halves in descending order.
    is_reversed: bool,
}

impl Search {
    /// The search for the numbers `match_mode` and `search_mode`, which are
    /// rounded down.
    ///
    /// The match mode 3, a regular expression, is not calculated.
    fn new(match_mode: f64, search_mode: f64, ctx: &Evaluator) -> Result<Self> {
        let match_mode = snapped_floor(match_mode);
        let search_mode = snapped_floor(search_mode);
        let matching = if match_mode == 0.0 {
            Matching::Equal
        } else if match_mode == -1.0 {
            Matching::Smaller
        } else if match_mode == 1.0 {
            Matching::Larger
        } else if match_mode == 2.0 {
            Matching::Wildcard
        } else if match_mode == 3.0 && search_mode.abs() == 1.0 {
            return Err(ctx.cannot_calculate("a regular expression in a lookup"));
        } else {
            return Err(value_error());
        };
        let is_binary = search_mode.abs() == 2.0;
        let is_known = is_binary || search_mode.abs() == 1.0;
        if !is_known || is_binary && matching == Matching::Wildcard {
            return Err(value_error());
        }
        Ok(Self {
            matching,
            is_binary,
            is_reversed: search_mode < 0.0,
        })
    }

    /// The position of `lookup` in `line`.
    fn find(self, lookup: &CellValue, line: &Line<'_>, ctx: &Evaluator) -> Result<Option<usize>> {
        if self.is_binary {
            return self.halve(lookup, line, ctx);
        }
        if self.matching == Matching::Wildcard && is_text(lookup) {
            let pattern = coerce_to_string(lookup);
            for (visited, index) in self.linear(line).enumerate() {
                self.charge_visit(visited, line, ctx)?;
                let CellValue::String(text) = line.get(index) else {
                    continue;
                };
                if wildcard_match_with_prepaid(text, &pattern, 0, ctx)? {
                    return Ok(Some(index));
                }
            }
            return Ok(None);
        }
        let wanted = match self.matching {
            Matching::Smaller => Some(Ordering::Less),
            Matching::Larger => Some(Ordering::Greater),
            _ => None,
        };
        let mut nearest: Option<(usize, &CellValue)> = None;
        for (visited, index) in self.linear(line).enumerate() {
            self.charge_visit(visited, line, ctx)?;
            let value = line.get(index);
            let place = charged_order(value, lookup, ctx)?;
            if place.is_eq() {
                return Ok(Some(index));
            }
            if Some(place) != wanted {
                continue;
            }
            let is_nearer = match nearest {
                Some((_, nearest)) => charged_order(value, nearest, ctx)? == place.reverse(),
                None => true,
            };
            if is_nearer {
                nearest = Some((index, value));
            }
        }
        Ok(nearest.map(|(index, _)| index))
    }

    /// Charges the next values of `line` before every 1,024th one that a search from end
    /// to end visits. The nearest value takes two comparisons of about 10 ns.
    fn charge_visit(self, visited: usize, line: &Line<'_>, ctx: &Evaluator) -> Result<()> {
        const BLOCK: usize = 1024;
        if !visited.is_multiple_of(BLOCK) {
            return Ok(());
        }
        let work = match self.matching {
            Matching::Equal | Matching::Wildcard => 1,
            Matching::Smaller | Matching::Larger => 3,
        };
        ctx.charge_match_work((line.stored - visited).min(BLOCK) as u64 * work)
    }

    /// The positions with different values, in the order of the search.
    fn linear(self, line: &Line<'_>) -> impl Iterator<Item = usize> {
        let (len, stored) = (line.len, line.stored);
        (0..stored).map(move |index| {
            if !self.is_reversed {
                index
            } else if index == 0 {
                len - 1
            } else {
                stored - 1 - index
            }
        })
    }

    /// The position that a binary search finds, which depends on the values that
    /// it visits when they are not sorted. After an equal value it goes on to the
    /// first one, or to the last one in descending order.
    fn halve(self, lookup: &CellValue, line: &Line<'_>, ctx: &Evaluator) -> Result<Option<usize>> {
        let (mut low, mut end) = (0, line.len);
        let mut equal = None;
        while low < end {
            let middle = low + (end - low - 1) / 2;
            let goes_left = match charged_order(line.get(middle), lookup, ctx)? {
                Ordering::Less => self.is_reversed,
                Ordering::Equal => {
                    equal = Some(middle);
                    !self.is_reversed
                }
                Ordering::Greater => !self.is_reversed,
            };
            if goes_left {
                end = middle;
            } else {
                low = middle + 1;
            }
        }
        let before = end.checked_sub(1);
        let after = Some(low).filter(|&low| low < line.len);
        Ok(equal.or(match (self.matching, self.is_reversed) {
            (Matching::Smaller, false) | (Matching::Larger, true) => before,
            (Matching::Smaller, true) | (Matching::Larger, false) => after,
            _ => None,
        }))
    }
}

/// The value to look up, which is blank when it is left out.
fn lookup_value(value: Option<&Option<CellValue>>) -> Result<CellValue> {
    checked(value.cloned().flatten().unwrap_or_default())
}

/// XMATCH(lookup_value, lookup_array, \[match_mode\], \[search_mode\]) - the
/// position of the value in a row or column.
fn xmatch_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    check_arg_count("XMATCH", args, 2, 4)?;
    let mut values = Vec::with_capacity(3);
    let first = ctx.eval_operand(&args[0], mode.of_operand())?;
    if let Operand::Scalar(value) = &first {
        checked(value.clone())?;
    }
    values.push(Some(first));
    let array = whole(&args[1], ctx, mode)?;
    let array = elements(array, "#N/A", ctx)?;
    for index in [2, 3] {
        let value = given(args, index).map(|arg| ctx.eval_operand(arg, mode.of_operand()));
        values.push(value.transpose()?);
    }
    let spreads = values
        .iter()
        .any(|value| matches!(value, Some(Operand::Array(_))));
    Options { values, spreads }.apply(ctx, |ctx, values| {
        let lookup = lookup_value(values.first())?;
        let line = Line::of(&array).ok_or_else(value_error)?;
        let match_mode = number_or(values, 1, 0.0, ctx)?;
        let search_mode = number_or(values, 2, 1.0, ctx)?;
        let search = Search::new(match_mode, search_mode, ctx)?;
        Ok(Value::Scalar(match search.find(&lookup, &line, ctx)? {
            Some(index) => CellValue::Number((index + 1) as f64),
            None => not_available(),
        }))
    })
}

/// XLOOKUP(lookup_value, lookup_array, return_array, \[if_not_found\],
/// \[match_mode\], \[search_mode\]) - the row or column of `return_array` at the
/// place of the value in `lookup_array`: a reference when `return_array` is one.
/// So can be `if_not_found`, which is #N/A when it is left out.
///
/// Of an array of lookup values the first one counts, except in an array formula
/// over several cells.
fn xlookup_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    check_arg_count("XLOOKUP", args, 3, 6)?;
    let mut options = Options::read(args, &[0], Arrays::Spread, ctx, mode)?;
    if let Some(Some(Operand::Scalar(value))) = options.values.first() {
        checked(value.clone())?;
    }
    let keys = whole(&args[1], ctx, mode)?;
    let keys = elements(keys, "#N/A", ctx)?;
    let results = whole(&args[2], ctx, mode)?;
    if matches!(&results, Value::Reference(reference) if reference.only_area().is_none()) {
        return Err(failure("#N/A"));
    }
    let modes = Options::read(args, &[4, 5], Arrays::Spread, ctx, mode)?;
    options.spreads |= modes.spreads;
    options.values.extend(modes.values);
    let spreads = options.spreads;
    let line = Line::of(&keys).ok_or_else(value_error)?;
    let (height, width) = shape_of(&results);
    let in_rows = if line.len == 1 {
        height == 1 || width != 1
    } else {
        line.is_column
    };
    if line.len != if in_rows { height } else { width } {
        return Err(value_error());
    }
    options.apply(ctx, |ctx, values| {
        let lookup = lookup_value(values.first())?;
        let match_mode = number_or(values, 1, 0.0, ctx)?;
        let search_mode = number_or(values, 2, 1.0, ctx)?;
        let search = Search::new(match_mode, search_mode, ctx)?;
        if let Some(index) = search.find(&lookup, &line, ctx)? {
            let found = index..index + 1;
            return if in_rows {
                part(&results, found, 0..width, ctx)
            } else {
                part(&results, 0..height, found, ctx)
            };
        }
        let Some(arg) = given(args, 3) else {
            return Err(failure("#N/A"));
        };
        match ctx.eval_value(arg, mode.of_branch())? {
            Value::Reference(_) if spreads => Err(value_error()),
            value => Ok(value),
        }
    })
}
