//! Lookup and reference formula functions: VLOOKUP, HLOOKUP, INDEX, MATCH,
//! LOOKUP, ROW, COLUMN, ROWS, COLUMNS, CHOOSE, ADDRESS.

use crate::cell::CellValue;
use crate::error::{Error, Result};
use crate::formula::ast::{CellReference, Expr};
use std::cmp::Ordering;

use crate::formula::eval::{
    blank_as_zero, coerce_to_number, coerce_to_string, compare_values, range_area, CellArea,
    Evaluator, RangeView, Run,
};
use crate::formula::functions::conversion::{
    checked_trunc_count, checked_trunc_i32, checked_trunc_i64,
};
use crate::formula::functions::{
    cell_value_as_wildcard_text, check_arg_count, check_text_bytes, finished_text, is_text,
    wildcard_match_with_prepaid, wildcard_pattern,
};
use crate::utils::cell_ref::{column_name_to_number, column_number_to_name};
use crate::utils::constants::{MAX_COLUMNS, MAX_ROWS};

/// Extract (start, end) CellReference pair from a Range expression.
fn extract_range(expr: &Expr) -> Result<(&CellReference, &CellReference)> {
    match expr {
        Expr::Range { start, end } => Ok((start, end)),
        _ => Err(Error::FormulaError(
            "expected a range reference".to_string(),
        )),
    }
}

/// Read a range, or the cells that an INDEX call selects, and return
/// (values, num_cols, num_rows).
fn read_range(expr: &Expr, ctx: &mut Evaluator) -> Result<(RangeView, usize, usize)> {
    let (values, area) = read_table(expr, ctx)?;
    Ok((values, area.width() as usize, area.height() as usize))
}

/// Read a range, or the cells that an INDEX call selects, with its place on
/// the sheet.
fn read_table(expr: &Expr, ctx: &mut Evaluator) -> Result<(RangeView, CellArea)> {
    let resolved = ctx.resolve_index(expr)?;
    let expr = resolved.as_deref().unwrap_or(expr);
    if let Some(code) = expr.error_code() {
        return Err(Error::FormulaError(code.to_string()));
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

/// The walk index of the last position, in `runs` order, whose value
/// compares to `lookup` other than `skip`; with `stop_early`, the walk
/// ends at the first value that compares as `skip`. Blank cells are passed
/// over, as in Excel's approximate lookups.
fn last_not<'v>(
    runs: impl Iterator<Item = Run<'v>>,
    lookup: &CellValue,
    skip: Ordering,
    stop_early: bool,
) -> Option<u64> {
    let mut best = None;
    for run in runs {
        let Run::Value { index, value } = run else {
            continue;
        };
        if compare_values(value, lookup) != skip {
            best = Some(index);
        } else if stop_early {
            break;
        }
    }
    best
}

/// The walk index of the first position, in `runs` order, whose value
/// equals `lookup`. A blank cell equals nothing. A text `lookup` with
/// `*`, `?`, or `~` is a wildcard pattern that only text cells match.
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
            None => compare_values(value, lookup) == Ordering::Equal,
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
pub fn fn_vlookup(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("VLOOKUP", args, 3, 4)?;
    let lookup_val = blank_as_zero(ctx.eval_expr(&args[0])?);
    let (values, num_cols, num_rows) = read_range(&args[1], ctx)?;
    let col_index = checked_trunc_count(coerce_to_number(&ctx.eval_expr(&args[2])?)?).unwrap_or(0);
    let range_lookup = if args.len() > 3 {
        match ctx.eval_expr(&args[3])? {
            CellValue::Bool(b) => b,
            v => coerce_to_number(&v)? != 0.0,
        }
    } else {
        true
    };

    if col_index < 1 || col_index > num_cols {
        return Ok(CellValue::Error("#REF!".to_string()));
    }

    let width = num_cols as u64;
    let first_column = values.runs_in(0, values.len(), width);
    debug_assert_eq!(values.len() / width, num_rows as u64);
    let row = if range_lookup {
        // Approximate match: the last row up to the first first-column
        // value greater than lookup_val.
        last_not(first_column, &lookup_val, Ordering::Greater, true)
    } else {
        first_equal(first_column, &lookup_val, ctx)?
    };
    match row {
        Some(row) => Ok(values.get(row * width + col_index as u64 - 1).clone()),
        None => Ok(CellValue::Error("#N/A".to_string())),
    }
}

/// HLOOKUP(lookup_value, table_array, row_index_num, \[range_lookup\]); blanks
/// and wildcards as in VLOOKUP.
pub fn fn_hlookup(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("HLOOKUP", args, 3, 4)?;
    let lookup_val = blank_as_zero(ctx.eval_expr(&args[0])?);
    let (values, num_cols, num_rows) = read_range(&args[1], ctx)?;
    let row_index = checked_trunc_count(coerce_to_number(&ctx.eval_expr(&args[2])?)?).unwrap_or(0);
    let range_lookup = if args.len() > 3 {
        match ctx.eval_expr(&args[3])? {
            CellValue::Bool(b) => b,
            v => coerce_to_number(&v)? != 0.0,
        }
    } else {
        true
    };

    if row_index < 1 || row_index > num_rows {
        return Ok(CellValue::Error("#REF!".to_string()));
    }

    let width = num_cols as u64;
    let first_row = values.runs_in(0, width, 1);
    let col = if range_lookup {
        last_not(first_row, &lookup_val, Ordering::Greater, true)
    } else {
        first_equal(first_row, &lookup_val, ctx)?
    };
    match col {
        Some(col) => Ok(values.get((row_index as u64 - 1) * width + col).clone()),
        None => Ok(CellValue::Error("#N/A".to_string())),
    }
}

/// INDEX(array, row_num, \[col_num\])
///
/// Without `col_num` the one number counts along an array of one row, and
/// otherwise is the row in the first column. A number of 0 selects the whole
/// row or column. A function that reads ranges receives the selected cells as
/// a range without calling this one; here they are a value, picked from more
/// than one cell as from a range (implicit intersection).
pub fn fn_index(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("INDEX", args, 2, 3)?;
    let (values, table) = read_table(&args[0], ctx)?;
    let selected = selected_area(table, args, ctx)?;
    let Some(offset) = ctx.scalar_range_offset(selected) else {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    };
    let row = u64::from(selected.min_row - table.min_row) + offset / selected.width();
    let col = u64::from(selected.min_col - table.min_col) + offset % selected.width();
    Ok(values.get(row * table.width() + col).clone())
}

/// The cells of `table` that the row and column numbers of the INDEX
/// arguments `args` select, #VALUE! when one of them is negative, or #REF! when
/// they lie outside it.
fn selected_area(table: CellArea, args: &[Expr], ctx: &mut Evaluator) -> Result<CellArea> {
    /// The first and last position that `number` selects among `count`
    /// positions from `first`; 0 selects all of them.
    fn select(number: f64, first: u32, count: u64) -> Option<(u32, u32)> {
        let count = u32::try_from(count).ok()?;
        match u32::try_from(checked_trunc_count(number)?).ok()? {
            0 => Some((first, first + (count - 1))),
            number if number <= count => {
                let position = first + (number - 1);
                Some((position, position))
            }
            _ => None,
        }
    }

    let first = coerce_to_number(&ctx.eval_expr(&args[1])?)?;
    let (row, col) = if args.len() > 2 {
        (first, coerce_to_number(&ctx.eval_expr(&args[2])?)?)
    } else if table.height() == 1 {
        (1.0, first)
    } else {
        (first, 1.0)
    };
    if row.trunc() < 0.0 || col.trunc() < 0.0 {
        return Err(Error::FormulaError("#VALUE!".to_string()));
    }
    let rows = select(row, table.min_row, table.height());
    let cols = select(col, table.min_col, table.width());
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
fn index_arguments(expr: &Expr) -> Option<&[Expr]> {
    match expr {
        Expr::Function { name, args }
            if name.eq_ignore_ascii_case("INDEX") && (2..=3).contains(&args.len()) =>
        {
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
        area = selected_area(area, args, ctx)?;
    }
    area_range(start, area)
}

/// Calls `visit` with every row and column number of `arg`, an INDEX call over
/// a range, and of the INDEX calls nested as its array. Finding the position of
/// `arg` with [`index_range`] evaluates these and nothing else. Any other `arg`
/// has none.
pub(crate) fn index_numbers<'e>(arg: &'e Expr, mut visit: impl FnMut(&'e Expr)) {
    let mut call = index_arguments(arg).filter(|args| indexes_range(args));
    while let Some(args) = call {
        args[1..].iter().for_each(&mut visit);
        call = index_arguments(&args[0]);
    }
}

/// Whether `arg` is an INDEX call over a range, so that the cells it stands for
/// are known only after its row and column numbers are.
pub(crate) fn is_selected_range(arg: &Expr) -> bool {
    index_arguments(arg).is_some_and(indexes_range)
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
/// exact match, wildcards as in VLOOKUP.
pub fn fn_match(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("MATCH", args, 2, 3)?;
    let lookup_val = blank_as_zero(ctx.eval_expr(&args[0])?);
    let (values, num_cols, num_rows) = read_range(&args[1], ctx)?;
    let match_type = if args.len() > 2 {
        let value = coerce_to_number(&ctx.eval_expr(&args[2])?)?;
        let Some(match_type) = checked_trunc_i32(value) else {
            return Ok(CellValue::Error("#N/A".to_string()));
        };
        match_type
    } else {
        1
    };

    // MATCH works on a 1-D array (single row or column)
    if num_rows != 1 && num_cols != 1 {
        return Ok(CellValue::Error("#N/A".to_string()));
    }

    let found = match match_type {
        // Exact match
        0 => first_equal(values.runs(), &lookup_val, ctx)?,
        // The last value <= lookup_val (data sorted ascending)
        1 => last_not(values.runs(), &lookup_val, Ordering::Greater, false),
        // The last value >= lookup_val (data sorted descending)
        -1 => last_not(values.runs(), &lookup_val, Ordering::Less, false),
        _ => None,
    };
    match found {
        Some(i) => Ok(CellValue::Number((i + 1) as f64)),
        None => Ok(CellValue::Error("#N/A".to_string())),
    }
}

/// LOOKUP(lookup_value, lookup_vector, \[result_vector\]) - vector form;
/// blanks as in VLOOKUP.
pub fn fn_lookup(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("LOOKUP", args, 2, 3)?;
    let lookup_val = blank_as_zero(ctx.eval_expr(&args[0])?);
    let (lookup_values, _, _) = read_range(&args[1], ctx)?;

    // Find largest value <= lookup_val (assumes sorted ascending)
    let idx = match last_not(lookup_values.runs(), &lookup_val, Ordering::Greater, false) {
        Some(i) => i,
        None => return Ok(CellValue::Error("#N/A".to_string())),
    };

    if args.len() > 2 {
        let (result_values, _, _) = read_range(&args[2], ctx)?;
        if idx < result_values.len() {
            Ok(result_values.get(idx).clone())
        } else {
            Ok(CellValue::Error("#N/A".to_string()))
        }
    } else {
        Ok(lookup_values.get(idx).clone())
    }
}

/// ROW([reference]) - returns the row number of a reference. An INDEX call
/// is a reference here and in COLUMN, ROWS, and COLUMNS.
pub fn fn_row(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ROW", args, 0, 1)?;
    if args.is_empty() {
        return Ok(CellValue::Number(ctx.position().1 as f64));
    }
    let resolved = ctx.resolve_index(&args[0])?;
    match resolved.as_deref().unwrap_or(&args[0]) {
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
    let resolved = ctx.resolve_index(&args[0])?;
    match resolved.as_deref().unwrap_or(&args[0]) {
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

/// ROWS(array) - returns the number of rows in a reference.
pub fn fn_rows(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ROWS", args, 1, 1)?;
    let resolved = ctx.resolve_index(&args[0])?;
    match resolved.as_deref().unwrap_or(&args[0]) {
        Expr::Range { start, end } => {
            let rows = (end.row.max(start.row) - end.row.min(start.row) + 1) as f64;
            Ok(CellValue::Number(rows))
        }
        Expr::CellRef(_) => Ok(CellValue::Number(1.0)),
        other => Ok(no_position(other)),
    }
}

/// COLUMNS(array) - returns the number of columns in a reference.
pub fn fn_columns(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("COLUMNS", args, 1, 1)?;
    let resolved = ctx.resolve_index(&args[0])?;
    match resolved.as_deref().unwrap_or(&args[0]) {
        Expr::Range { start, end } => {
            let start_col = column_name_to_number(&start.col)?;
            let end_col = column_name_to_number(&end.col)?;
            let cols = (start_col.max(end_col) - start_col.min(end_col) + 1) as f64;
            Ok(CellValue::Number(cols))
        }
        Expr::CellRef(_) => Ok(CellValue::Number(1.0)),
        other => Ok(no_position(other)),
    }
}

/// CHOOSE(index_num, value1, \[value2\], ...) - returns value at given index.
pub fn fn_choose(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("CHOOSE", args, 2, 255)?;
    let index = checked_trunc_count(coerce_to_number(&ctx.eval_expr(&args[0])?)?).unwrap_or(0);
    if index < 1 || index >= args.len() {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    }
    ctx.eval_expr(&args[index])
}

/// Whether a formula must put the sheet name `name` in apostrophes: it holds
/// a character other than a letter, a digit, `_`, or `.`, starts with a digit
/// or `.`, or reads as a cell reference in the A1 or the R1C1 style.
fn sheet_name_needs_quotes(name: &str) -> bool {
    let is_name_char = |ch: char| ch.is_alphanumeric() || matches!(ch, '_' | '.');
    let starts_name = name.starts_with(|ch: char| ch.is_alphabetic() || ch == '_');
    if !starts_name || !name.chars().all(is_name_char) {
        return true;
    }
    let is_digit = |ch: char| ch.is_ascii_digit();
    let (letters, digits) = name.split_at(name.find(is_digit).unwrap_or(name.len()));
    let is_a1 = column_name_to_number(letters).is_ok()
        && digits
            .parse::<u32>()
            .is_ok_and(|row| (1..=MAX_ROWS).contains(&row));
    let after_row = name
        .strip_prefix(['R', 'r'])
        .map_or(name, |rest| rest.trim_start_matches(is_digit));
    let after_column = after_row
        .strip_prefix(['C', 'c'])
        .map_or(after_row, |rest| rest.trim_start_matches(is_digit));
    is_a1 || after_column.is_empty()
}

/// ADDRESS(row_num, column_num, \[abs_num\], \[a1\], \[sheet_text\])
///
/// A row or column outside the grid gives #VALUE!, and a sheet name is
/// quoted where a formula needs it to be.
pub fn fn_address(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ADDRESS", args, 2, 5)?;
    let row = coerce_to_number(&ctx.eval_expr(&args[0])?)?;
    let col = coerce_to_number(&ctx.eval_expr(&args[1])?)?;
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
        let value = coerce_to_number(&ctx.eval_expr(&args[2])?)?;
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
            v => coerce_to_number(&v)? != 0.0,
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
