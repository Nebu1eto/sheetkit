//! Lookup and reference formula functions: VLOOKUP, HLOOKUP, INDEX, MATCH,
//! LOOKUP, ROW, COLUMN, ROWS, COLUMNS, CHOOSE, ADDRESS.

use crate::cell::CellValue;
use crate::error::{Error, Result};
use crate::formula::ast::{CellReference, Expr};
use std::cmp::Ordering;

use crate::formula::eval::{
    blank_as_zero, coerce_to_bool, coerce_to_string, compare_keys, equal_by_character, range_area,
    CellArea, Evaluator, RangeView, Run,
};
use crate::formula::functions::conversion::{
    checked_trunc_count, checked_trunc_i32, checked_trunc_i64, snapped_floor,
};
use crate::formula::functions::reads::unwrapped;
use crate::formula::functions::{
    cell_value_as_wildcard_text, check_arg_count, check_text_bytes, finished_text, is_index,
    is_text, wildcard_match_with_prepaid, wildcard_pattern,
};
use crate::formula::value::{Mode, Reference, ReferenceArea, Value};
use crate::utils::cell_ref::{column_name_to_number, column_number_to_name};
use crate::utils::constants::{MAX_COLUMNS, MAX_ROWS};

/// The corners of a reference, which for one cell are the same.
fn extract_range(expr: &Expr) -> Result<(&CellReference, &CellReference)> {
    match expr {
        Expr::Range { start, end } => Ok((start, end)),
        Expr::CellRef(cell) => Ok((cell, cell)),
        _ => Err(Error::FormulaError(
            "expected a range reference".to_string(),
        )),
    }
}

/// Read a range, one cell, or the cells that an INDEX call selects, with the
/// place on the sheet, or an array as if it started at A1.
fn read_table(expr: &Expr, ctx: &mut Evaluator) -> Result<(RangeView, CellArea)> {
    let resolved = ctx.resolve_index(expr)?;
    let expr = resolved.as_deref().unwrap_or(expr);
    if let Some(code) = expr.error_code() {
        return Err(Error::FormulaError(code.to_string()));
    }
    if let Expr::Array(array) = expr {
        let values = ctx.read_array(array)?;
        let area = values.area();
        return Ok((values, area));
    }
    let (start, end) = extract_range(expr)?;
    let area = table_area(start, end)?;
    let values = ctx.read_range(start, end)?;
    Ok((values, area))
}

/// The rectangle of a range reference, or #REF! when a column is outside
/// the grid.
fn table_area(start: &CellReference, end: &CellReference) -> Result<CellArea> {
    range_area(start, end).ok_or_else(|| Error::FormulaError("#REF!".to_string()))
}

/// The type of a lookup key. An approximate lookup compares only keys of the
/// type of the lookup value.
#[derive(Clone, Copy, PartialEq, Eq)]
enum KeyType {
    Number,
    Text,
    Logical,
}

impl KeyType {
    /// The type of `value`, or `None` for a blank or an error.
    fn of(value: &CellValue) -> Option<Self> {
        match value {
            CellValue::Number(_) | CellValue::Date(_) => Some(Self::Number),
            CellValue::String(_) | CellValue::RichString(_) => Some(Self::Text),
            CellValue::Bool(_) => Some(Self::Logical),
            CellValue::Formula { result, .. } => result.as_deref().and_then(Self::of),
            CellValue::Empty | CellValue::Error(_) => None,
        }
    }
}

/// The keys of a lookup: `count` positions of `values`, `step` apart from the
/// first one.
struct Keys<'v> {
    values: &'v RangeView,
    step: u64,
    count: u64,
}

impl<'v> Keys<'v> {
    /// The keys in the first column of `values`, which has `area`.
    fn first_column(values: &'v RangeView, area: CellArea) -> Self {
        Self {
            values,
            step: area.width(),
            count: area.height(),
        }
    }

    /// The keys in the first row of `values`, which has `area`.
    fn first_row(values: &'v RangeView, area: CellArea) -> Self {
        Self {
            values,
            step: 1,
            count: area.width(),
        }
    }

    /// Walks the keys from the position `from` up to and without `end`, whose
    /// indices count from `from`.
    fn runs(&self, from: u64, end: u64) -> impl Iterator<Item = Run<'v>> {
        let to = end
            .checked_sub(1)
            .map_or(0, |last| last.saturating_mul(self.step) + 1);
        self.values
            .runs_in(from.saturating_mul(self.step), to, self.step)
    }

    /// Every key.
    fn all(&self) -> impl Iterator<Item = Run<'v>> {
        self.runs(0, self.count)
    }

    /// The key that Excel finds for `lookup` in ascending keys: the last of the
    /// adjacent keys that are equal to it, or else one that is smaller.
    ///
    /// A binary search, whose result on keys in another order depends on the
    /// keys that it visits. When the middle key has another type, the next one
    /// of the right type takes its place, and the part to the left follows when
    /// there is none.
    fn ascending(&self, lookup: &CellValue, ctx: &Evaluator) -> Result<Option<u64>> {
        let key_type = KeyType::of(lookup);
        let (mut low, mut end) = (0, self.count);
        let mut smaller = None;
        while low < end {
            let middle = low + (end - low - 1) / 2;
            let candidate = self.runs(middle, end).find_map(|run| match run {
                Run::Value { index, value } if KeyType::of(value) == key_type => {
                    Some((middle + index, value))
                }
                _ => None,
            });
            let Some((position, value)) = candidate else {
                end = middle;
                continue;
            };
            match ctx.compare_keys(value, lookup)? {
                Ordering::Less => {
                    smaller = Some(position);
                    low = position + 1;
                }
                Ordering::Equal => return self.last_equal(position, lookup, ctx).map(Some),
                Ordering::Greater => end = middle,
            }
        }
        Ok(smaller)
    }

    /// The last of the adjacent keys from `position` on that equal `lookup`, as
    /// the one there does.
    fn last_equal(&self, position: u64, lookup: &CellValue, ctx: &Evaluator) -> Result<u64> {
        let key_type = KeyType::of(lookup);
        let mut last = position;
        for run in self.runs(position + 1, self.count) {
            let is_equal = match run {
                Run::Value { value, .. } => {
                    KeyType::of(value) == key_type && ctx.compare_keys(value, lookup)?.is_eq()
                }
                Run::Empty => false,
            };
            if !is_equal {
                break;
            }
            last += 1;
        }
        Ok(last)
    }

    /// The key that Excel finds for `lookup` in descending keys: the first equal
    /// one, or else the last one before the first smaller key.
    fn descending(&self, lookup: &CellValue, ctx: &Evaluator) -> Result<Option<u64>> {
        let key_type = KeyType::of(lookup);
        let mut larger = None;
        for run in self.all() {
            let Run::Value { index, value } = run else {
                continue;
            };
            if KeyType::of(value) != key_type {
                continue;
            }
            match ctx.compare_keys(value, lookup)? {
                Ordering::Less => break,
                Ordering::Equal => return Ok(Some(index)),
                Ordering::Greater => larger = Some(index),
            }
        }
        Ok(larger)
    }
}

/// Whether `key` is the value `lookup` of an exact lookup. Text compares
/// character by character.
fn same_key(key: &CellValue, lookup: &CellValue, ctx: &Evaluator) -> Result<bool> {
    let (is_equal, work) = match (key, lookup) {
        (CellValue::String(key), CellValue::String(lookup)) => equal_by_character(key, lookup),
        _ if is_text(key) && is_text(lookup) => {
            equal_by_character(&coerce_to_string(key), &coerce_to_string(lookup))
        }
        _ => (compare_keys(key, lookup).is_eq(), 0),
    };
    ctx.charge_comparison(work)?;
    Ok(is_equal)
}

/// The walk index of the first position, in `runs` order, whose value
/// equals `lookup`, by [`same_key`]. A blank cell equals nothing. A text
/// `lookup` with `*`, `?`, or `~` is a wildcard pattern that only text cells
/// match.
fn first_equal<'v>(
    runs: impl Iterator<Item = Run<'v>>,
    lookup: &CellValue,
    ctx: &Evaluator,
) -> Result<Option<u64>> {
    let pattern = wildcard_pattern(lookup);
    for run in runs {
        let Run::Value { index, value } = run else {
            continue;
        };
        let matched = match &pattern {
            None => same_key(value, lookup, ctx)?,
            Some(pattern) if is_text(value) => {
                let (text, prepaid_bytes) = cell_value_as_wildcard_text(value, ctx)?;
                wildcard_match_with_prepaid(&text, pattern, prepaid_bytes, ctx)?
            }
            Some(_) => false,
        };
        if matched {
            return Ok(Some(index));
        }
    }
    Ok(None)
}

/// VLOOKUP(lookup_value, table_array, col_index_num, \[range_lookup\]); a
/// blank lookup value means 0, and blank keys never match. An exact lookup
/// of a text value honours the wildcards `*` and `?` and the escape `~`.
/// `col_index_num` matters only once a row is found.
pub fn fn_vlookup(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("VLOOKUP", args, 3, 4)?;
    let lookup_val = blank_as_zero(ctx.eval_expr(&args[0])?);
    let (values, area) = read_table(&args[1], ctx)?;
    let col_index = ctx.eval_number(&args[2])?;
    let keys = Keys::first_column(&values, area);
    let Some(row) = table_line(&keys, &lookup_val, args.get(3), ctx)? else {
        return Ok(CellValue::Error("#N/A".to_string()));
    };
    let col = line_index(col_index, area.width())?;
    Ok(values.get(row * area.width() + col).clone())
}

/// HLOOKUP(lookup_value, table_array, row_index_num, \[range_lookup\]); blanks,
/// wildcards, and `row_index_num` as in VLOOKUP.
pub fn fn_hlookup(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("HLOOKUP", args, 3, 4)?;
    let lookup_val = blank_as_zero(ctx.eval_expr(&args[0])?);
    let (values, area) = read_table(&args[1], ctx)?;
    let row_index = ctx.eval_number(&args[2])?;
    let keys = Keys::first_row(&values, area);
    let Some(col) = table_line(&keys, &lookup_val, args.get(3), ctx)? else {
        return Ok(CellValue::Error("#N/A".to_string()));
    };
    let row = line_index(row_index, area.height())?;
    Ok(values.get(row * area.width() + col).clone())
}

/// The row that VLOOKUP, or the column that HLOOKUP, finds: approximately
/// unless `range_lookup` is given and false.
fn table_line(
    keys: &Keys<'_>,
    lookup: &CellValue,
    range_lookup: Option<&Expr>,
    ctx: &mut Evaluator,
) -> Result<Option<u64>> {
    let approximate = match range_lookup {
        Some(arg) => coerce_to_bool(&ctx.eval_expr(arg)?)?,
        None => true,
    };
    if approximate {
        keys.ascending(lookup, ctx)
    } else {
        first_equal(keys.all(), lookup, ctx)
    }
}

/// The offset of the row or column `number`, counted from 1, of a table with
/// `count` of them.
///
/// # Errors
///
/// #VALUE! for a number below 1 and #REF! for one after the last.
fn line_index(number: f64, count: u64) -> Result<u64> {
    let error = |code: &str| Err(Error::FormulaError(code.to_string()));
    match checked_trunc_count(snapped_floor(number)) {
        None | Some(0) => error("#VALUE!"),
        Some(number) if number as u64 > count => error("#REF!"),
        Some(number) => Ok(number as u64 - 1),
    }
}

/// INDEX(array, row_num, \[col_num\])
///
/// Without `col_num` the one number counts along a range or an array of one row
/// or one column. An array with more of both gives the whole row, and a range
/// #REF!. A number of 0 selects the whole row or column. A function that reads ranges receives the selected cells as
/// a range without calling this one; here they are a value, picked from more
/// than one cell as from a range (implicit intersection).
pub fn fn_index(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("INDEX", args, 2, 3)?;
    let (values, table) = read_table(&args[0], ctx)?;
    let selected = selected_area(table, false, args, ctx)?;
    let Some(offset) = ctx.scalar_range_offset(selected) else {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    };
    let row = u64::from(selected.min_row - table.min_row) + offset / selected.width();
    let col = u64::from(selected.min_col - table.min_col) + offset % selected.width();
    Ok(values.get(row * table.width() + col).clone())
}

/// The first and last position that the row or column `number` of an INDEX call
/// selects among `count` positions from `first`; 0 selects all of them. `None`
/// for a negative number and one beyond them.
pub(crate) fn selected_positions(number: f64, first: u32, count: u64) -> Option<(u32, u32)> {
    let count = u32::try_from(count).ok()?;
    match u32::try_from(checked_trunc_count(snapped_floor(number))?).ok()? {
        0 => Some((first, first + (count - 1))),
        number if number <= count => {
            let position = first + (number - 1);
            Some((position, position))
        }
        _ => None,
    }
}

/// The cells of `table` that the row and column numbers of the INDEX
/// arguments `args` select, #VALUE! when one of them is negative, or #REF! when
/// they lie outside it.
fn selected_area(
    table: CellArea,
    is_array: bool,
    args: &[Expr],
    ctx: &mut Evaluator,
) -> Result<CellArea> {
    let first = snapped_floor(ctx.eval_number(&args[1])?);
    let (row, col) = if args.len() > 2 {
        (first, snapped_floor(ctx.eval_number(&args[2])?))
    } else if table.height() == 1 {
        (1.0, first)
    } else if table.width() == 1 || is_array {
        (first, 0.0)
    } else if first < 0.0 {
        (first, 1.0)
    } else {
        return Err(Error::FormulaError("#REF!".to_string()));
    };
    if row < 0.0 || col < 0.0 {
        return Err(Error::FormulaError("#VALUE!".to_string()));
    }
    let rows = selected_positions(row, table.min_row, table.height());
    let cols = selected_positions(col, table.min_col, table.width());
    let (Some((min_row, max_row)), Some((min_col, max_col))) = (rows, cols) else {
        return Err(Error::FormulaError("#REF!".to_string()));
    };
    Ok(CellArea {
        min_col,
        min_row,
        max_col,
        max_row,
    })
}

/// The arguments of the INDEX call `expr`, or `None` for any other
/// expression and a wrong argument count.
pub(crate) fn index_arguments(expr: &Expr) -> Option<&[Expr]> {
    match expr {
        Expr::Function { name, args } if is_index(name) && (2..=3).contains(&args.len()) => {
            Some(args)
        }
        _ => None,
    }
}

/// Whether INDEX called with `args` selects cells of a range, directly or
/// through further INDEX calls.
pub(crate) fn indexes_range(args: &[Expr]) -> bool {
    if !(2..=3).contains(&args.len()) {
        return false;
    }
    let mut table = &args[0];
    while let Some(inner) = index_arguments(table) {
        table = &inner[0];
    }
    matches!(table, Expr::Range { .. })
}

/// The range that INDEX selects when called with `args`, for which
/// [`indexes_range`] holds; the cells are not read. INDEX calls nested as
/// the array are resolved from the inside out without recursion.
pub(crate) fn index_range(args: &[Expr], ctx: &mut Evaluator) -> Result<Expr> {
    let mut calls = vec![args];
    let mut table = &args[0];
    while let Some(inner) = index_arguments(table) {
        calls.push(inner);
        table = &inner[0];
    }
    let (start, end) = extract_range(table)?;
    let mut area = table_area(start, end)?;
    for args in calls.into_iter().rev() {
        area = selected_area(area, false, args, ctx)?;
    }
    area_range(start, area)
}

/// The reference to `area` on the sheet of `origin`.
pub(crate) fn area_range(origin: &CellReference, area: CellArea) -> Result<Expr> {
    let corner = |col, row| -> Result<CellReference> {
        Ok(CellReference {
            col: column_number_to_name(col)?,
            row,
            abs_col: false,
            abs_row: false,
            sheet: origin.sheet.clone(),
        })
    };
    Ok(Expr::Range {
        start: corner(area.min_col, area.min_row)?,
        end: corner(area.max_col, area.max_row)?,
    })
}

/// MATCH(lookup_value, lookup_array, \[match_type\]); blanks and, for an
/// exact match, wildcards as in VLOOKUP. Only the sign of `match_type` counts.
pub fn fn_match(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("MATCH", args, 2, 3)?;
    let lookup_val = blank_as_zero(ctx.eval_expr(&args[0])?);
    let (values, area) = read_table(&args[1], ctx)?;
    let match_type = match args.get(2) {
        Some(arg) => ctx.eval_number(arg)?,
        None => 1.0,
    };

    // MATCH works on a 1-D array (single row or column)
    if area.height() != 1 && area.width() != 1 {
        return Ok(CellValue::Error("#N/A".to_string()));
    }

    let keys = Keys {
        values: &values,
        step: 1,
        count: values.len(),
    };
    let found = if match_type > 0.0 {
        keys.ascending(&lookup_val, ctx)?
    } else if match_type < 0.0 {
        keys.descending(&lookup_val, ctx)?
    } else {
        first_equal(values.runs(), &lookup_val, ctx)?
    };
    match found {
        Some(i) => Ok(CellValue::Number((i + 1) as f64)),
        None => Ok(CellValue::Error("#N/A".to_string())),
    }
}

/// LOOKUP(lookup_value, lookup_vector, \[result_vector\]); blanks as in
/// VLOOKUP.
///
/// The keys are the first row of an array with more columns than rows, and
/// otherwise its first column. Without `result_vector` the result is in the last
/// row or column. A result vector shorter than the keys goes on in its
/// direction, and a single cell to the right.
pub fn fn_lookup(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("LOOKUP", args, 2, 3)?;
    let lookup_val = blank_as_zero(ctx.eval_expr(&args[0])?);
    let (values, area) = read_table(&args[1], ctx)?;
    let in_row = area.width() > area.height();
    let keys = if in_row {
        Keys::first_row(&values, area)
    } else {
        Keys::first_column(&values, area)
    };
    let Some(found) = keys.ascending(&lookup_val, ctx)? else {
        return Ok(CellValue::Error("#N/A".to_string()));
    };
    let Some(result_vector) = args.get(2) else {
        let offset = if in_row {
            (area.height() - 1) * area.width() + found
        } else {
            (found + 1) * area.width() - 1
        };
        return Ok(values.get(offset).clone());
    };

    let resolved = ctx.resolve_index(result_vector)?;
    let result_vector = resolved.as_deref().unwrap_or(result_vector);
    let (results, area) = read_table(result_vector, ctx)?;
    if area.width() != 1 && area.height() != 1 {
        return Ok(CellValue::Error("#N/A".to_string()));
    }
    if found < results.len() {
        return Ok(results.get(found).clone());
    }
    if matches!(result_vector, Expr::Array(_)) {
        return Ok(CellValue::Error("#N/A".to_string()));
    }
    let (col, row) = if area.height() == 1 {
        (u64::from(area.min_col) + found, u64::from(area.min_row))
    } else {
        (u64::from(area.min_col), u64::from(area.min_row) + found)
    };
    if col > u64::from(MAX_COLUMNS) || row > u64::from(MAX_ROWS) {
        return Ok(CellValue::Number(0.0));
    }
    let (col, row) = (col as u32, row as u32);
    let (origin, _) = extract_range(result_vector)?;
    let cell = area_range(
        origin,
        CellArea {
            min_col: col,
            min_row: row,
            max_col: col,
            max_row: row,
        },
    )?;
    let (results, _) = read_table(&cell, ctx)?;
    Ok(results.get(0).clone())
}

/// [`fn_index`] with evaluated arguments: gives the selected cells as a
/// reference, or the selected elements of an array. A fourth argument is the
/// number of the area in a reference to several.
pub(crate) fn index_value(args: &[Expr], ctx: &mut Evaluator, _: Mode) -> Result<Value> {
    check_arg_count("INDEX", args, 2, 4)?;
    let error = |code: &str| Err(Error::FormulaError(code.to_string()));
    if let Some(code) = args[0].error_code() {
        return error(code);
    }
    let reference = Reference::of_argument(&args[0]);
    let areas = reference
        .as_ref()
        .map_or(1, |reference| reference.areas().len());
    let numbers = &args[..args.len().min(3)];
    let number = match args.get(3) {
        Some(arg) => checked_trunc_count(snapped_floor(ctx.eval_number(arg)?)).unwrap_or(0),
        None => 1,
    };
    if number == 0 {
        return error("#VALUE!");
    }
    if number > areas {
        return error("#REF!");
    }
    if let Some(reference) = reference {
        let ReferenceArea { sheet, area } = reference.areas()[number - 1].clone();
        let selected = selected_area(area, false, numbers, ctx)?;
        return Ok(Value::Reference(Reference::single(sheet, selected)));
    }
    let Expr::Array(array) = &args[0] else {
        return error("#VALUE!");
    };
    let array = array.value();
    let whole = CellArea {
        min_col: 1,
        min_row: 1,
        max_col: array.columns() as u32,
        max_row: array.rows() as u32,
    };
    let selected = selected_area(whole, true, numbers, ctx)?;
    let (row, column) = (selected.min_row as usize - 1, selected.min_col as usize - 1);
    if selected.len() == 1 {
        return Ok(Value::Scalar(array.get(row, column).clone()));
    }
    let (rows, columns) = (selected.height() as usize, selected.width() as usize);
    let stored_rows = array.stored_rows().saturating_sub(row).clamp(1, rows);
    let mut result = ctx.new_array(rows, stored_rows, columns)?;
    for offset in 0..stored_rows * columns {
        let value = array.get(row + offset / columns, column + offset % columns);
        result.push(ctx.charge_output(value.clone())?)?;
    }
    result.finish().map(Value::Array)
}

/// [`fn_row`] with an evaluated argument: gives the number of every row of a
/// reference where a range is an array.
pub(crate) fn row_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    match args.first().and_then(Reference::of_argument) {
        Some(reference) => {
            let area = reference.areas()[0].area;
            line_numbers(area.min_row, area.height() as usize, 1, ctx, mode)
        }
        None if args.is_empty() && mode == Mode::Cells => {
            let CellArea {
                min_row, max_row, ..
            } = ctx.filled;
            line_numbers(min_row, (max_row - min_row + 1) as usize, 1, ctx, mode)
        }
        None => fn_row(args, ctx).map(Value::Scalar),
    }
}

/// [`fn_column`] with an evaluated argument, as [`row_value`] for ROW.
pub(crate) fn column_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    match args.first().and_then(Reference::of_argument) {
        Some(reference) => {
            let area = reference.areas()[0].area;
            line_numbers(area.min_col, 1, area.width() as usize, ctx, mode)
        }
        None if args.is_empty() && mode == Mode::Cells => {
            let CellArea {
                min_col, max_col, ..
            } = ctx.filled;
            line_numbers(min_col, 1, (max_col - min_col + 1) as usize, ctx, mode)
        }
        None => fn_column(args, ctx).map(Value::Scalar),
    }
}

/// The numbers from `first` on in an array of `rows` by `columns`, or the first
/// one alone in an ordinary formula.
fn line_numbers(
    first: u32,
    rows: usize,
    columns: usize,
    ctx: &mut Evaluator,
    mode: Mode,
) -> Result<Value> {
    if mode.intersects() || rows * columns == 1 {
        return Ok(Value::Scalar(CellValue::Number(f64::from(first))));
    }
    let mut array = ctx.new_array(rows, rows, columns)?;
    let numbers = (first..).take(rows * columns).map(f64::from);
    array.extend(numbers.map(CellValue::Number))?;
    array.finish().map(Value::Array)
}

/// ROW([reference]) - returns the row number of a reference. An INDEX call
/// is a reference here and in COLUMN, ROWS, and COLUMNS.
pub fn fn_row(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ROW", args, 0, 1)?;
    if args.is_empty() {
        return Ok(CellValue::Number(ctx.position().1 as f64));
    }
    let arg = unwrapped(&args[0]);
    let resolved = ctx.resolve_index(arg)?;
    match resolved.as_deref().unwrap_or(arg) {
        Expr::CellRef(cell_ref) => Ok(CellValue::Number(cell_ref.row as f64)),
        Expr::Range { start, .. } => Ok(CellValue::Number(start.row as f64)),
        other => Ok(no_position(other)),
    }
}

/// The result of a position function for `arg`, which is no reference: the
/// error in its place, or #VALUE!.
fn no_position(arg: &Expr) -> CellValue {
    CellValue::Error(arg.error_code().unwrap_or("#VALUE!").to_string())
}

/// COLUMN([reference]) - returns the column number of a reference.
pub fn fn_column(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("COLUMN", args, 0, 1)?;
    if args.is_empty() {
        return Ok(CellValue::Number(ctx.position().0 as f64));
    }
    let arg = unwrapped(&args[0]);
    let resolved = ctx.resolve_index(arg)?;
    match resolved.as_deref().unwrap_or(arg) {
        Expr::CellRef(cell_ref) => {
            let col = column_name_to_number(&cell_ref.col)?;
            Ok(CellValue::Number(col as f64))
        }
        Expr::Range { start, .. } => {
            let col = column_name_to_number(&start.col)?;
            Ok(CellValue::Number(col as f64))
        }
        other => Ok(no_position(other)),
    }
}

/// ROWS(array) - returns the number of rows in a reference or an array; one
/// value has one row and column.
pub fn fn_rows(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ROWS", args, 1, 1)?;
    let arg = unwrapped(&args[0]);
    let resolved = ctx.resolve_index(arg)?;
    match resolved.as_deref().unwrap_or(arg) {
        Expr::Range { start, end } => {
            let rows = (end.row.max(start.row) - end.row.min(start.row) + 1) as f64;
            Ok(CellValue::Number(rows))
        }
        Expr::CellRef(_) => Ok(CellValue::Number(1.0)),
        Expr::Array(array) => Ok(CellValue::Number(array.rows() as f64)),
        other => ctx.eval_expr(other).map(|_| CellValue::Number(1.0)),
    }
}

/// COLUMNS(array) - returns the number of columns in a reference or an array.
pub fn fn_columns(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("COLUMNS", args, 1, 1)?;
    let arg = unwrapped(&args[0]);
    let resolved = ctx.resolve_index(arg)?;
    match resolved.as_deref().unwrap_or(arg) {
        Expr::Range { start, end } => {
            let start_col = column_name_to_number(&start.col)?;
            let end_col = column_name_to_number(&end.col)?;
            let cols = (start_col.max(end_col) - start_col.min(end_col) + 1) as f64;
            Ok(CellValue::Number(cols))
        }
        Expr::CellRef(_) => Ok(CellValue::Number(1.0)),
        Expr::Array(array) => Ok(CellValue::Number(array.columns() as f64)),
        other => ctx.eval_expr(other).map(|_| CellValue::Number(1.0)),
    }
}

/// CHOOSE(index_num, value1, \[value2\], ...) - returns value at given index.
pub fn fn_choose(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("CHOOSE", args, 2, 255)?;
    let index = checked_trunc_count(ctx.eval_number(&args[0])?).unwrap_or(0);
    if index < 1 || index >= args.len() {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    }
    ctx.eval_expr(&args[index])
}

/// Whether ADDRESS puts the sheet name `name` in apostrophes: it holds a
/// character other than a letter, a digit, `_`, `.`, `\`, or `?`, starts with
/// a digit, `.`, or `?`, or reads as a logical value or as a reference in the
/// R1C1 style. A workbook name in brackets may come first.
///
/// Names like `A1` stay as they are, although a formula has to quote them;
/// `crate::sheet::needs_quotes_in_formula` decides about formulas.
fn sheet_name_needs_quotes(name: &str) -> bool {
    let is_name_char = |ch: char| ch.is_alphanumeric() || matches!(ch, '_' | '.' | '\\' | '?');
    let name = match name.strip_prefix('[').and_then(|name| name.split_once(']')) {
        Some((book, sheet)) if book.chars().all(is_name_char) => sheet,
        _ => name,
    };
    let starts_name = name.starts_with(|ch: char| ch.is_alphabetic() || matches!(ch, '_' | '\\'));
    if !starts_name || !name.chars().all(is_name_char) {
        return true;
    }
    if name.eq_ignore_ascii_case("TRUE") || name.eq_ignore_ascii_case("FALSE") {
        return true;
    }
    let is_digit = |ch: char| ch.is_ascii_digit();
    let after_row = name
        .strip_prefix(['R', 'r'])
        .map_or(name, |rest| rest.trim_start_matches(is_digit));
    let after_column = after_row
        .strip_prefix(['C', 'c'])
        .map_or(after_row, |rest| rest.trim_start_matches(is_digit));
    after_column.is_empty()
}

/// ADDRESS(row_num, column_num, \[abs_num\], \[a1\], \[sheet_text\])
///
/// A row or column outside the grid gives #VALUE!, and a sheet name is
/// quoted where Excel's ADDRESS quotes it.
pub fn fn_address(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ADDRESS", args, 2, 5)?;
    let row = snapped_floor(ctx.eval_number(&args[0])?);
    let col = snapped_floor(ctx.eval_number(&args[1])?);
    let (Some(row), Some(col)) = (
        checked_trunc_i64(row, 0, i64::from(u32::MAX)),
        checked_trunc_i64(col, 0, i64::from(u32::MAX)),
    ) else {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    };
    let (Ok(row), Ok(col)) = (u32::try_from(row), u32::try_from(col)) else {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    };
    let abs_num = if args.len() > 2 {
        let value = snapped_floor(ctx.eval_number(&args[2])?);
        let Some(abs_num) = checked_trunc_i32(value) else {
            return Ok(CellValue::Error("#VALUE!".to_string()));
        };
        abs_num
    } else {
        1
    };
    // a1 parameter (default true = A1 style, false = R1C1 style)
    let a1 = if args.len() > 3 {
        match ctx.eval_expr(&args[3])? {
            CellValue::Bool(b) => b,
            v => ctx.number(&v)? != 0.0,
        }
    } else {
        true
    };
    let sheet_text = if args.len() > 4 {
        Some(coerce_to_string(&ctx.eval_expr(&args[4])?))
    } else {
        None
    };

    if !(1..=MAX_COLUMNS).contains(&col) || !(1..=MAX_ROWS).contains(&row) {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    }

    let col_name = column_number_to_name(col)?;

    let address = if a1 {
        match abs_num {
            1 => format!("${col_name}${row}"), // absolute row and column
            2 => format!("{col_name}${row}"),  // absolute row
            3 => format!("${col_name}{row}"),  // absolute column
            4 => format!("{col_name}{row}"),   // relative
            _ => return Ok(CellValue::Error("#VALUE!".to_string())),
        }
    } else {
        // R1C1 style
        match abs_num {
            1 => format!("R{row}C{col}"),
            2 => format!("R{row}C[{col}]"),
            3 => format!("R[{row}]C{col}"),
            4 => format!("R[{row}]C[{col}]"),
            _ => return Ok(CellValue::Error("#VALUE!".to_string())),
        }
    };

    if let Some(mut sheet) = sheet_text {
        if !sheet.is_empty() && sheet_name_needs_quotes(&sheet) {
            check_text_bytes(ctx, sheet.len().saturating_mul(2).saturating_add(2))?;
            sheet = format!("'{}'", sheet.replace('\'', "''"));
        }
        check_text_bytes(
            ctx,
            sheet.len().saturating_add(1).saturating_add(address.len()),
        )?;
        Ok(CellValue::String(format!("{sheet}!{address}")))
    } else {
        finished_text(ctx, address)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::formula::eval::{evaluate, CellSnapshot};
    use crate::formula::parser::parse_formula;

    fn eval(formula: &str) -> CellValue {
        let snap = CellSnapshot::new("Sheet1".to_string());
        let expr = parse_formula(formula).unwrap();
        evaluate(&expr, &snap).unwrap()
    }

    fn eval_with_data(formula: &str, snap: &CellSnapshot) -> CellValue {
        let expr = parse_formula(formula).unwrap();
        evaluate(&expr, snap).unwrap()
    }

    #[test]
    fn test_vlookup_exact() {
        let mut snap = CellSnapshot::new("Sheet1".to_string());
        // Column A: keys, Column B: values
        snap.set_cell("Sheet1", 1, 1, CellValue::Number(1.0));
        snap.set_cell("Sheet1", 2, 1, CellValue::String("one".to_string()));
        snap.set_cell("Sheet1", 1, 2, CellValue::Number(2.0));
        snap.set_cell("Sheet1", 2, 2, CellValue::String("two".to_string()));
        snap.set_cell("Sheet1", 1, 3, CellValue::Number(3.0));
        snap.set_cell("Sheet1", 2, 3, CellValue::String("three".to_string()));

        assert_eq!(
            eval_with_data("VLOOKUP(2,A1:B3,2,FALSE)", &snap),
            CellValue::String("two".to_string())
        );
    }

    #[test]
    fn test_vlookup_not_found() {
        let mut snap = CellSnapshot::new("Sheet1".to_string());
        snap.set_cell("Sheet1", 1, 1, CellValue::Number(1.0));
        snap.set_cell("Sheet1", 2, 1, CellValue::String("one".to_string()));

        assert_eq!(
            eval_with_data("VLOOKUP(99,A1:B1,2,FALSE)", &snap),
            CellValue::Error("#N/A".to_string())
        );
    }

    #[test]
    fn test_vlookup_approximate() {
        let mut snap = CellSnapshot::new("Sheet1".to_string());
        snap.set_cell("Sheet1", 1, 1, CellValue::Number(10.0));
        snap.set_cell("Sheet1", 2, 1, CellValue::String("ten".to_string()));
        snap.set_cell("Sheet1", 1, 2, CellValue::Number(20.0));
        snap.set_cell("Sheet1", 2, 2, CellValue::String("twenty".to_string()));
        snap.set_cell("Sheet1", 1, 3, CellValue::Number(30.0));
        snap.set_cell("Sheet1", 2, 3, CellValue::String("thirty".to_string()));

        assert_eq!(
            eval_with_data("VLOOKUP(25,A1:B3,2,TRUE)", &snap),
            CellValue::String("twenty".to_string())
        );
    }

    #[test]
    fn test_hlookup_exact() {
        let mut snap = CellSnapshot::new("Sheet1".to_string());
        // Row 1: keys, Row 2: values
        snap.set_cell("Sheet1", 1, 1, CellValue::Number(1.0));
        snap.set_cell("Sheet1", 2, 1, CellValue::Number(2.0));
        snap.set_cell("Sheet1", 3, 1, CellValue::Number(3.0));
        snap.set_cell("Sheet1", 1, 2, CellValue::String("one".to_string()));
        snap.set_cell("Sheet1", 2, 2, CellValue::String("two".to_string()));
        snap.set_cell("Sheet1", 3, 2, CellValue::String("three".to_string()));

        assert_eq!(
            eval_with_data("HLOOKUP(2,A1:C2,2,FALSE)", &snap),
            CellValue::String("two".to_string())
        );
    }

    #[test]
    fn test_index_basic() {
        let mut snap = CellSnapshot::new("Sheet1".to_string());
        snap.set_cell("Sheet1", 1, 1, CellValue::Number(1.0));
        snap.set_cell("Sheet1", 2, 1, CellValue::Number(2.0));
        snap.set_cell("Sheet1", 1, 2, CellValue::Number(3.0));
        snap.set_cell("Sheet1", 2, 2, CellValue::Number(4.0));

        assert_eq!(
            eval_with_data("INDEX(A1:B2,2,2)", &snap),
            CellValue::Number(4.0)
        );
    }

    #[test]
    fn test_match_exact() {
        let mut snap = CellSnapshot::new("Sheet1".to_string());
        snap.set_cell("Sheet1", 1, 1, CellValue::String("apple".to_string()));
        snap.set_cell("Sheet1", 1, 2, CellValue::String("banana".to_string()));
        snap.set_cell("Sheet1", 1, 3, CellValue::String("cherry".to_string()));

        assert_eq!(
            eval_with_data(r#"MATCH("banana",A1:A3,0)"#, &snap),
            CellValue::Number(2.0)
        );
    }

    #[test]
    fn test_match_not_found() {
        let mut snap = CellSnapshot::new("Sheet1".to_string());
        snap.set_cell("Sheet1", 1, 1, CellValue::Number(1.0));
        snap.set_cell("Sheet1", 1, 2, CellValue::Number(2.0));

        assert_eq!(
            eval_with_data("MATCH(99,A1:A2,0)", &snap),
            CellValue::Error("#N/A".to_string())
        );
    }

    #[test]
    fn test_lookup_vector() {
        let mut snap = CellSnapshot::new("Sheet1".to_string());
        snap.set_cell("Sheet1", 1, 1, CellValue::Number(1.0));
        snap.set_cell("Sheet1", 1, 2, CellValue::Number(2.0));
        snap.set_cell("Sheet1", 1, 3, CellValue::Number(3.0));
        snap.set_cell("Sheet1", 2, 1, CellValue::String("one".to_string()));
        snap.set_cell("Sheet1", 2, 2, CellValue::String("two".to_string()));
        snap.set_cell("Sheet1", 2, 3, CellValue::String("three".to_string()));

        assert_eq!(
            eval_with_data("LOOKUP(2,A1:A3,B1:B3)", &snap),
            CellValue::String("two".to_string())
        );
    }

    #[test]
    fn test_rows() {
        assert_eq!(eval("ROWS(A1:A10)"), CellValue::Number(10.0));
    }

    #[test]
    fn test_columns() {
        assert_eq!(eval("COLUMNS(A1:D1)"), CellValue::Number(4.0));
    }

    #[test]
    fn test_choose() {
        assert_eq!(
            eval(r#"CHOOSE(2,"a","b","c")"#),
            CellValue::String("b".to_string())
        );
    }

    #[test]
    fn test_choose_out_of_range() {
        assert_eq!(
            eval(r#"CHOOSE(5,"a","b","c")"#),
            CellValue::Error("#VALUE!".to_string())
        );
    }

    #[test]
    fn test_address_absolute() {
        assert_eq!(eval("ADDRESS(1,1)"), CellValue::String("$A$1".to_string()));
    }

    #[test]
    fn test_address_relative() {
        assert_eq!(eval("ADDRESS(1,1,4)"), CellValue::String("A1".to_string()));
    }

    #[test]
    fn test_address_with_sheet() {
        assert_eq!(
            eval(r#"ADDRESS(1,1,1,TRUE,"Sheet2")"#),
            CellValue::String("Sheet2!$A$1".to_string())
        );
    }
}
