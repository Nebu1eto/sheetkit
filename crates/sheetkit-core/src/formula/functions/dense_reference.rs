//! Test oracle: the dense range-reading code that the sparse range reads
//! replaced.
//!
//! Each body below is a copy of the function of the same name as it was
//! before range reads skipped empty cells: every range is materialized with
//! [`Evaluator::expand_range`], directly or through [`flat_values`] and
//! [`argument_values`]. Only the visibility of each signature differs. Tests select these bodies with
//! `RangeReadMode::Reference` and compare every other mode against them.
//!
//! The bodies follow Excel's blank-cell rules in the same way as the
//! functions they mirror: a range where one value is expected reads the
//! cell [`Evaluator::scalar_range_offset`] picks; AND, OR and XOR without a
//! value give #VALUE!; COUNTBLANK counts empty text; IMSUM and IMPRODUCT
//! count blanks as 0; lookups take a blank lookup value as 0 and pass over
//! blank cells. Criteria use the shared matcher, and an INDEX call given as
//! a range is resolved by the shared [`Evaluator::resolve_index`]. The rules
//! changed since then are written here a second time: wildcard lookups, the
//! cells INDEX selects as a value, the shape of a sum range, errors in summed
//! cells, and the text that AND, OR and XOR ignore.

use crate::cell::CellValue;
use crate::date_serial::CivilDate;
use crate::error::{Error, Result};
use crate::formula::ast::{CellReference, Expr};
use crate::formula::eval::{
    blank_as_zero, coerce_to_bool, coerce_to_number, coerce_to_string, compare_numbers,
    compare_values, range_area, reference_number, CellArea, Evaluator,
};
use crate::formula::functions::conversion::{
    checked_trunc_count, checked_trunc_i32, checked_trunc_i64,
};
use crate::formula::functions::date_time::{is_serial_weekday, workday_date, workday_serial};
use crate::formula::functions::engineering::{format_complex, parse_complex};
use crate::formula::functions::{
    chars_equal_case_insensitive, check_arg_count, is_empty_text, matches_prepared_criteria,
    prepare_criteria, strip_function_prefix, tokenize_wildcard_pattern,
    wildcard_pattern_token_count, Builtin, FunctionFn, WildcardToken,
};
use crate::utils::cell_ref::{column_name_to_number, column_number_to_name};

/// `builtin`, the function called `name`, with its dense body when it reads
/// ranges.
pub(crate) fn substitute(name: &str, builtin: Builtin) -> Builtin {
    let name = name.to_ascii_uppercase();
    Builtin {
        func: lookup(strip_function_prefix(&name)).unwrap_or(builtin.func),
        ..builtin
    }
}

/// The value of every argument in order, each range expanded row by row.
fn flat_values(ctx: &mut Evaluator, args: &[Expr]) -> Result<Vec<CellValue>> {
    let mut values = Vec::new();
    for arg in args {
        let resolved = ctx.resolve_index(arg)?;
        match resolved.as_deref().unwrap_or(arg) {
            Expr::Range { start, end } => values.extend(ctx.expand_range(start, end)?),
            arg => values.push(ctx.eval_expr(arg)?),
        }
    }
    Ok(values)
}

/// The values of one range parameter: the cells of a range, or the one value
/// of any other expression. An error literal in its place fails.
fn argument_values(arg: &Expr, ctx: &mut Evaluator) -> Result<Vec<CellValue>> {
    let resolved = ctx.resolve_index(arg)?;
    match resolved.as_deref().unwrap_or(arg) {
        Expr::Range { start, end } => ctx.expand_range(start, end),
        arg => match arg.error_code() {
            Some(code) => Err(Error::FormulaError(code.to_string())),
            None => Ok(vec![ctx.eval_expr(arg)?]),
        },
    }
}

/// The cells of `arg`, the last argument of SUMIF or AVERAGEIF, one for each
/// position of `criteria_range`, the first one: counted from the top-left
/// cell of `arg`, and ending at the edge of the grid.
fn aligned_values(
    arg: &Expr,
    criteria_range: &Expr,
    ctx: &mut Evaluator,
) -> Result<Vec<CellValue>> {
    let shape = ctx.resolve_index(criteria_range)?;
    let (cols, rows) = match shape.as_deref().unwrap_or(criteria_range) {
        Expr::Range { start, end } => {
            let start_col = column_name_to_number(&start.col)?;
            let end_col = column_name_to_number(&end.col)?;
            (start_col.abs_diff(end_col), start.row.abs_diff(end.row))
        }
        _ => (0, 0),
    };
    let resolved = ctx.resolve_index(arg)?;
    let arg = resolved.as_deref().unwrap_or(arg);
    let (first, last) = match arg {
        Expr::Range { start, end } => (start, end),
        Expr::CellRef(_) if cols == 0 && rows == 0 => return argument_values(arg, ctx),
        Expr::CellRef(cell) => (cell, cell),
        _ => return argument_values(arg, ctx),
    };
    let col = column_name_to_number(&first.col)?.min(column_name_to_number(&last.col)?);
    let row = first.row.min(last.row);
    if col + cols > 16_384 && rows > 0 {
        return Err(Error::FormulaError("#REF!".to_string()));
    }
    let corner = |col: u32, row: u32| -> Result<CellReference> {
        Ok(CellReference {
            col: column_number_to_name(col)?,
            row,
            ..first.clone()
        })
    };
    let start = corner(col, row)?;
    let end = corner((col + cols).min(16_384), (row + rows).min(1_048_576))?;
    ctx.expand_range(&start, &end)
}

/// The error in a cell, if it holds one.
fn cell_error(value: &CellValue) -> Option<CellValue> {
    matches!(value, CellValue::Error(_)).then(|| value.clone())
}

/// The logical values of the arguments of AND, OR and XOR: numbers and
/// booleans of references, and every direct argument that is not blank.
fn logical_values(ctx: &mut Evaluator, args: &[Expr]) -> Result<Vec<bool>> {
    let mut truths = Vec::new();
    for arg in args {
        let resolved = ctx.resolve_index(arg)?;
        let arg = resolved.as_deref().unwrap_or(arg);
        let (cells, reference) = match arg {
            Expr::Range { start, end } => (ctx.expand_range(start, end)?, true),
            _ => (vec![ctx.eval_expr(arg)?], matches!(arg, Expr::CellRef(_))),
        };
        for cell in cells {
            match cell {
                CellValue::Empty => {}
                CellValue::String(_) | CellValue::RichString(_) if reference => {}
                cell => truths.push(coerce_to_bool(&cell)?),
            }
        }
    }
    Ok(truths)
}

/// Whether the key `cell` equals the value `lookup` of an exact lookup, which
/// is a wildcard pattern when it is text with `*`, `?` or `~`.
fn exact_key(cell: &CellValue, lookup: &CellValue, ctx: &Evaluator) -> Result<bool> {
    let pattern = match lookup {
        CellValue::String(_) | CellValue::RichString(_) => coerce_to_string(lookup),
        _ => String::new(),
    };
    if !pattern.contains(['*', '?', '~']) {
        return Ok(!matches!(cell, CellValue::Empty)
            && compare_values(cell, lookup) == std::cmp::Ordering::Equal);
    }
    match cell {
        CellValue::String(text) => wildcard_match_with_prepaid(text, &pattern, 0, ctx),
        CellValue::RichString(_) => {
            let text = coerce_to_string(cell);
            let bytes = text.len() as u64;
            ctx.charge_match_work(bytes)?;
            wildcard_match_with_prepaid(&text, &pattern, bytes, ctx)
        }
        _ => Ok(false),
    }
}

/// Returns the dense body of a function that reads ranges, or `None` for
/// functions whose code did not change.
fn lookup(name: &str) -> Option<FunctionFn> {
    match name {
        "COUNT" => Some(fn_count),
        "COUNTA" => Some(fn_counta),
        "AND" => Some(fn_and),
        "OR" => Some(fn_or),
        "SUMIF" => Some(fn_sumif),
        "SUMIFS" => Some(fn_sumifs),
        "AVERAGEIF" => Some(fn_averageif),
        "AVERAGEIFS" => Some(fn_averageifs),
        "COUNTBLANK" => Some(fn_countblank),
        "COUNTIF" => Some(fn_countif),
        "COUNTIFS" => Some(fn_countifs),
        "LARGE" => Some(fn_large),
        "SMALL" => Some(fn_small),
        "RANK" => Some(fn_rank),
        "XOR" => Some(fn_xor),
        "IMSUM" => Some(fn_imsum),
        "IMPRODUCT" => Some(fn_improduct),
        "VLOOKUP" => Some(fn_vlookup),
        "HLOOKUP" => Some(fn_hlookup),
        "INDEX" => Some(fn_index),
        "MATCH" => Some(fn_match),
        "LOOKUP" => Some(fn_lookup),
        _ => None,
    }
}

/// `Evaluator::collect_numbers`.
pub(crate) fn collect_numbers(ctx: &mut Evaluator, args: &[Expr]) -> Result<Vec<f64>> {
    let mut nums = Vec::new();
    for arg in args {
        let resolved = ctx.resolve_index(arg)?;
        let arg = resolved.as_deref().unwrap_or(arg);
        match arg {
            Expr::Range { start, end } => {
                let values = ctx.expand_range(start, end)?;
                for v in values {
                    if let CellValue::Error(error) = v {
                        return Err(Error::FormulaError(error));
                    }
                    if let Some(n) = reference_number(&v) {
                        nums.push(n);
                    }
                }
            }
            Expr::CellRef(_) => {
                let v = ctx.eval_expr(arg)?;
                if let CellValue::Error(error) = v {
                    return Err(Error::FormulaError(error));
                }
                if let Some(n) = reference_number(&v) {
                    nums.push(n);
                }
            }
            _ => {
                let v = ctx.eval_expr(arg)?;
                nums.push(coerce_to_number(&v)?);
            }
        }
    }
    Ok(nums)
}

/// The range arm of `Evaluator::eval_inner`: a range where one value is
/// expected returns the cell `Evaluator::scalar_range_offset` picks, or
/// #VALUE! when it picks none.
pub(crate) fn scalar_range(
    ctx: &mut Evaluator,
    start: &CellReference,
    end: &CellReference,
) -> Result<CellValue> {
    let offset = range_area(start, end).and_then(|area| ctx.scalar_range_offset(area));
    let vals = ctx.expand_range(start, end)?;
    Ok(match offset {
        Some(offset) => vals
            .into_iter()
            .nth(usize::try_from(offset).unwrap_or(usize::MAX))
            .unwrap_or(CellValue::Empty),
        None => CellValue::Error("#VALUE!".to_string()),
    })
}

pub(crate) fn fn_count(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("COUNT", args, 1, 255)?;
    let mut count = 0usize;
    for arg in args {
        let resolved = ctx.resolve_index(arg)?;
        let arg = resolved.as_deref().unwrap_or(arg);
        match arg {
            Expr::Range { start, end } => {
                let values = ctx.expand_range(start, end)?;
                count += values
                    .iter()
                    .filter(|v| crate::formula::eval::reference_number(v).is_some())
                    .count();
            }
            Expr::CellRef(_) => {
                let v = ctx.eval_expr(arg)?;
                count += usize::from(crate::formula::eval::reference_number(&v).is_some());
            }
            _ => {
                let v = ctx.eval_expr(arg)?;
                let counted = !matches!(v, CellValue::Error(_))
                    && crate::formula::eval::coerce_to_number(&v).is_ok_and(f64::is_finite);
                count += usize::from(counted);
            }
        }
    }
    Ok(CellValue::Number(count as f64))
}

pub(crate) fn fn_counta(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("COUNTA", args, 1, 255)?;
    let values = flat_values(ctx, args)?;
    let count = values
        .iter()
        .filter(|v| !matches!(v, CellValue::Empty))
        .count();
    Ok(CellValue::Number(count as f64))
}

pub(crate) fn fn_and(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("AND", args, 1, 255)?;
    let truths = logical_values(ctx, args)?;
    if truths.is_empty() {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    }
    Ok(CellValue::Bool(truths.iter().all(|truth| *truth)))
}

pub(crate) fn fn_or(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("OR", args, 1, 255)?;
    let truths = logical_values(ctx, args)?;
    if truths.is_empty() {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    }
    Ok(CellValue::Bool(truths.contains(&true)))
}

pub(crate) fn fn_sumif(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("SUMIF", args, 2, 3)?;
    let range_vals = argument_values(&args[0], ctx)?;
    let criteria_val = ctx.eval_expr(&args[1])?;
    let criteria = prepare_criteria(criteria_val, ctx)?;
    let sum_vals = if args.len() == 3 {
        aligned_values(&args[2], &args[0], ctx)?
    } else {
        range_vals.clone()
    };
    let mut total = 0.0;
    for (i, rv) in range_vals.iter().enumerate() {
        if matches_prepared_criteria(rv, &criteria, ctx)? {
            if let Some(error) = sum_vals.get(i).and_then(cell_error) {
                return Ok(error);
            }
            if let Some(n) = sum_vals.get(i).and_then(reference_number) {
                total += n;
            }
        }
    }
    Ok(CellValue::Number(total))
}

pub(crate) fn fn_sumifs(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("SUMIFS", args, 3, 255)?;
    if !(args.len() - 1).is_multiple_of(2) {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    }
    let sum_vals = argument_values(&args[0], ctx)?;
    let pair_count = (args.len() - 1) / 2;
    let mut criteria_ranges: Vec<Vec<CellValue>> = Vec::with_capacity(pair_count);
    let mut criteria_values = Vec::with_capacity(pair_count);
    for i in 0..pair_count {
        let range_vals = argument_values(&args[1 + i * 2], ctx)?;
        let crit_val = ctx.eval_expr(&args[2 + i * 2])?;
        criteria_ranges.push(range_vals);
        criteria_values.push(prepare_criteria(crit_val, ctx)?);
    }
    let mut total = 0.0;
    for (idx, sv) in sum_vals.iter().enumerate() {
        let mut all_match = true;
        for (range_vals, criteria) in criteria_ranges.iter().zip(criteria_values.iter()) {
            let Some(value) = range_vals.get(idx) else {
                all_match = false;
                break;
            };
            if !matches_prepared_criteria(value, criteria, ctx)? {
                all_match = false;
                break;
            }
        }
        if all_match {
            if let Some(error) = cell_error(sv) {
                return Ok(error);
            }
            if let Some(n) = reference_number(sv) {
                total += n;
            }
        }
    }
    Ok(CellValue::Number(total))
}

pub(crate) fn fn_averageif(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("AVERAGEIF", args, 2, 3)?;
    let range_vals = argument_values(&args[0], ctx)?;
    let criteria_val = ctx.eval_expr(&args[1])?;
    let criteria = prepare_criteria(criteria_val, ctx)?;
    let avg_vals = if args.len() == 3 {
        aligned_values(&args[2], &args[0], ctx)?
    } else {
        range_vals.clone()
    };
    let mut sum = 0.0;
    let mut count = 0u64;
    for (i, rv) in range_vals.iter().enumerate() {
        if matches_prepared_criteria(rv, &criteria, ctx)? {
            if let Some(error) = avg_vals.get(i).and_then(cell_error) {
                return Ok(error);
            }
            if let Some(n) = avg_vals.get(i).and_then(reference_number) {
                sum += n;
                count += 1;
            }
        }
    }
    if count == 0 {
        return Ok(CellValue::Error("#DIV/0!".to_string()));
    }
    Ok(CellValue::Number(sum / count as f64))
}

pub(crate) fn fn_averageifs(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("AVERAGEIFS", args, 3, 255)?;
    if !(args.len() - 1).is_multiple_of(2) {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    }
    let avg_vals = argument_values(&args[0], ctx)?;
    let pair_count = (args.len() - 1) / 2;
    let mut criteria_ranges: Vec<Vec<CellValue>> = Vec::with_capacity(pair_count);
    let mut criteria_values = Vec::with_capacity(pair_count);
    for i in 0..pair_count {
        let range_vals = argument_values(&args[1 + i * 2], ctx)?;
        let crit_val = ctx.eval_expr(&args[2 + i * 2])?;
        criteria_ranges.push(range_vals);
        criteria_values.push(prepare_criteria(crit_val, ctx)?);
    }
    let mut sum = 0.0;
    let mut count = 0u64;
    for (idx, sv) in avg_vals.iter().enumerate() {
        let mut all_match = true;
        for (range_vals, criteria) in criteria_ranges.iter().zip(criteria_values.iter()) {
            let Some(value) = range_vals.get(idx) else {
                all_match = false;
                break;
            };
            if !matches_prepared_criteria(value, criteria, ctx)? {
                all_match = false;
                break;
            }
        }
        if all_match {
            if let Some(error) = cell_error(sv) {
                return Ok(error);
            }
            if let Some(n) = reference_number(sv) {
                sum += n;
                count += 1;
            }
        }
    }
    if count == 0 {
        return Ok(CellValue::Error("#DIV/0!".to_string()));
    }
    Ok(CellValue::Number(sum / count as f64))
}

pub(crate) fn fn_countblank(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("COUNTBLANK", args, 1, 1)?;
    let values = argument_values(&args[0], ctx)?;
    let count = values
        .iter()
        .filter(|v| matches!(v, CellValue::Empty) || is_empty_text(v))
        .count();
    Ok(CellValue::Number(count as f64))
}

pub(crate) fn fn_countif(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("COUNTIF", args, 2, 2)?;
    let range_vals = argument_values(&args[0], ctx)?;
    let criteria_val = ctx.eval_expr(&args[1])?;
    let criteria = prepare_criteria(criteria_val, ctx)?;
    let mut count = 0usize;
    for value in &range_vals {
        if matches_prepared_criteria(value, &criteria, ctx)? {
            count += 1;
        }
    }
    Ok(CellValue::Number(count as f64))
}

pub(crate) fn fn_countifs(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("COUNTIFS", args, 2, 255)?;
    if !args.len().is_multiple_of(2) {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    }
    let pair_count = args.len() / 2;
    let mut criteria_ranges: Vec<Vec<CellValue>> = Vec::with_capacity(pair_count);
    let mut criteria_values = Vec::with_capacity(pair_count);
    for i in 0..pair_count {
        let range_vals = argument_values(&args[i * 2], ctx)?;
        let crit_val = ctx.eval_expr(&args[i * 2 + 1])?;
        criteria_ranges.push(range_vals);
        criteria_values.push(prepare_criteria(crit_val, ctx)?);
    }
    let len = criteria_ranges.first().map_or(0, |r| r.len());
    let mut count = 0u64;
    for idx in 0..len {
        let mut all_match = true;
        for (range_vals, criteria) in criteria_ranges.iter().zip(criteria_values.iter()) {
            let Some(value) = range_vals.get(idx) else {
                all_match = false;
                break;
            };
            if !matches_prepared_criteria(value, criteria, ctx)? {
                all_match = false;
                break;
            }
        }
        if all_match {
            count += 1;
        }
    }
    Ok(CellValue::Number(count as f64))
}

pub(crate) fn fn_large(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("LARGE", args, 2, 2)?;
    let mut nums = argument_values(&args[0], ctx)?
        .iter()
        .filter_map(reference_number)
        .collect::<Vec<f64>>();
    let k = checked_trunc_count(coerce_to_number(&ctx.eval_expr(&args[1])?)?).unwrap_or(0);
    if k == 0 || k > nums.len() {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    nums.sort_by(|a, b| b.partial_cmp(a).unwrap_or(std::cmp::Ordering::Equal));
    Ok(CellValue::Number(nums[k - 1]))
}

pub(crate) fn fn_small(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("SMALL", args, 2, 2)?;
    let mut nums = argument_values(&args[0], ctx)?
        .iter()
        .filter_map(reference_number)
        .collect::<Vec<f64>>();
    let k = checked_trunc_count(coerce_to_number(&ctx.eval_expr(&args[1])?)?).unwrap_or(0);
    if k == 0 || k > nums.len() {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    nums.sort_by(|a, b| a.partial_cmp(b).unwrap_or(std::cmp::Ordering::Equal));
    Ok(CellValue::Number(nums[k - 1]))
}

pub(crate) fn fn_rank(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("RANK", args, 2, 3)?;
    let number = coerce_to_number(&ctx.eval_expr(&args[0])?)?;
    let ref_vals = argument_values(&args[1], ctx)?;
    let order = if args.len() > 2 {
        let value = coerce_to_number(&ctx.eval_expr(&args[2])?)?;
        let Some(order) = checked_trunc_i64(value, i64::MIN, i64::MAX) else {
            return Ok(CellValue::Error("#NUM!".to_string()));
        };
        order
    } else {
        0
    };
    let nums: Vec<f64> = ref_vals.iter().filter_map(reference_number).collect();
    let orderings: Vec<_> = nums.iter().map(|&n| compare_numbers(n, number)).collect();
    // If the number is not in the list, return #N/A
    if !orderings.contains(&std::cmp::Ordering::Equal) {
        return Ok(CellValue::Error("#N/A".to_string()));
    }
    // Descending counts the greater numbers, ascending the lesser ones.
    let before = if order == 0 {
        std::cmp::Ordering::Greater
    } else {
        std::cmp::Ordering::Less
    };
    let rank = orderings.iter().filter(|&&o| o == before).count() + 1;
    Ok(CellValue::Number(rank as f64))
}

pub(crate) fn fn_xor(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("XOR", args, 1, 255)?;
    let truths = logical_values(ctx, args)?;
    if truths.is_empty() {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    }
    Ok(CellValue::Bool(
        truths.into_iter().fold(false, |odd, truth| odd ^ truth),
    ))
}

pub(crate) fn fn_imsum(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("IMSUM", args, 1, 255)?;
    let mut real_sum = 0.0;
    let mut imag_sum = 0.0;
    let values = flat_values(ctx, args)?;
    for v in &values {
        if matches!(v, CellValue::Empty) {
            continue;
        }
        let s = coerce_to_string(v);
        match parse_complex(&s) {
            Some((r, i)) => {
                real_sum += r;
                imag_sum += i;
            }
            None => return Ok(CellValue::Error("#NUM!".to_string())),
        }
    }
    Ok(CellValue::String(format_complex(real_sum, imag_sum, "i")))
}

pub(crate) fn fn_improduct(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("IMPRODUCT", args, 1, 255)?;
    let values = flat_values(ctx, args)?;
    let mut real = 1.0;
    let mut imag = 0.0;
    let mut blank = false;
    for v in &values {
        if matches!(v, CellValue::Empty) {
            blank = true;
            continue;
        }
        let s = coerce_to_string(v);
        match parse_complex(&s) {
            Some((r, i)) => {
                let new_real = real * r - imag * i;
                let new_imag = real * i + imag * r;
                real = new_real;
                imag = new_imag;
            }
            None => return Ok(CellValue::Error("#NUM!".to_string())),
        }
    }
    if blank {
        return Ok(CellValue::String(format_complex(0.0, 0.0, "i")));
    }
    Ok(CellValue::String(format_complex(real, imag, "i")))
}

pub(crate) fn extract_range(expr: &Expr) -> Result<(&CellReference, &CellReference)> {
    match expr {
        Expr::Range { start, end } => Ok((start, end)),
        _ => Err(Error::FormulaError(
            "expected a range reference".to_string(),
        )),
    }
}

pub(crate) fn read_range(
    expr: &Expr,
    ctx: &mut Evaluator,
) -> Result<(Vec<CellValue>, usize, usize)> {
    let (values, area) = read_table(expr, ctx)?;
    Ok((values, area.width() as usize, area.height() as usize))
}

/// The cells of a range, or of the range an INDEX call selects, and its place
/// on the sheet.
fn read_table(expr: &Expr, ctx: &mut Evaluator) -> Result<(Vec<CellValue>, CellArea)> {
    let resolved = ctx.resolve_index(expr)?;
    let expr = resolved.as_deref().unwrap_or(expr);
    if let Some(code) = expr.error_code() {
        return Err(Error::FormulaError(code.to_string()));
    }
    let (start, end) = extract_range(expr)?;
    let start_col = column_name_to_number(&start.col)?;
    let end_col = column_name_to_number(&end.col)?;
    let min_col = start_col.min(end_col);
    let max_col = start_col.max(end_col);
    let min_row = start.row.min(end.row);
    let max_row = start.row.max(end.row);
    let values = ctx.expand_range(start, end)?;
    let area = CellArea {
        min_col,
        min_row,
        max_col,
        max_row,
    };
    Ok((values, area))
}

pub(crate) fn fn_vlookup(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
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

    if range_lookup {
        // Approximate match: find largest value <= lookup_val in first column
        let mut best_row: Option<usize> = None;
        for r in 0..num_rows {
            let cell = &values[r * num_cols];
            if matches!(cell, CellValue::Empty) {
                continue;
            }
            if compare_values(cell, &lookup_val) != std::cmp::Ordering::Greater {
                best_row = Some(r);
            } else {
                break;
            }
        }
        match best_row {
            Some(r) => Ok(values[r * num_cols + col_index - 1].clone()),
            None => Ok(CellValue::Error("#N/A".to_string())),
        }
    } else {
        // Exact match
        for r in 0..num_rows {
            if exact_key(&values[r * num_cols], &lookup_val, ctx)? {
                return Ok(values[r * num_cols + col_index - 1].clone());
            }
        }
        Ok(CellValue::Error("#N/A".to_string()))
    }
}

pub(crate) fn fn_hlookup(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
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

    if range_lookup {
        let mut best_col: Option<usize> = None;
        for (c, cell) in values.iter().enumerate().take(num_cols) {
            if matches!(cell, CellValue::Empty) {
                continue;
            }
            if compare_values(cell, &lookup_val) != std::cmp::Ordering::Greater {
                best_col = Some(c);
            } else {
                break;
            }
        }
        match best_col {
            Some(c) => Ok(values[(row_index - 1) * num_cols + c].clone()),
            None => Ok(CellValue::Error("#N/A".to_string())),
        }
    } else {
        for (c, cell) in values.iter().enumerate().take(num_cols) {
            if exact_key(cell, &lookup_val, ctx)? {
                return Ok(values[(row_index - 1) * num_cols + c].clone());
            }
        }
        Ok(CellValue::Error("#N/A".to_string()))
    }
}

pub(crate) fn fn_index(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("INDEX", args, 2, 3)?;
    let (values, table) = read_table(&args[0], ctx)?;
    let (num_cols, num_rows) = (table.width() as usize, table.height() as usize);
    let mut numbers = Vec::new();
    let mut is_negative = false;
    for arg in &args[1..] {
        let number = coerce_to_number(&ctx.eval_expr(arg)?)?;
        is_negative |= number.trunc() < 0.0;
        numbers.push(checked_trunc_count(number));
    }
    if is_negative {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    }
    let (row_num, col_num) = match numbers[..] {
        [col] if num_rows == 1 => (Some(1), col),
        [row] => (row, Some(1)),
        [row, col, ..] => (row, col),
        [] => (None, None),
    };
    let (Some(row_num), Some(col_num)) = (row_num, col_num) else {
        return Ok(CellValue::Error("#REF!".to_string()));
    };
    if row_num > num_rows || col_num > num_cols {
        return Ok(CellValue::Error("#REF!".to_string()));
    }
    // The cells INDEX selects, listed one by one with their position.
    let selected: Vec<(u32, u32)> = (table.min_row..=table.max_row)
        .flat_map(|row| (table.min_col..=table.max_col).map(move |col| (row, col)))
        .filter(|&(row, col)| {
            (row_num == 0 || (row - table.min_row) as usize == row_num - 1)
                && (col_num == 0 || (col - table.min_col) as usize == col_num - 1)
        })
        .collect();
    let (first, last) = (selected[0], selected[selected.len() - 1]);
    let picked = ctx.scalar_range_offset(CellArea {
        min_col: first.1,
        min_row: first.0,
        max_col: last.1,
        max_row: last.0,
    });
    let Some(picked) = picked else {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    };
    let (row, col) = selected[picked as usize];
    let offset = (row - table.min_row) as usize * num_cols + (col - table.min_col) as usize;
    Ok(values[offset].clone())
}

pub(crate) fn fn_match(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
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
    let items: &[CellValue] = if num_rows == 1 || num_cols == 1 {
        &values
    } else {
        return Ok(CellValue::Error("#N/A".to_string()));
    };

    let items = items
        .iter()
        .enumerate()
        .filter(|(_, v)| !matches!(v, CellValue::Empty));
    match match_type {
        0 => {
            // Exact match
            for (i, v) in items {
                if exact_key(v, &lookup_val, ctx)? {
                    return Ok(CellValue::Number((i + 1) as f64));
                }
            }
            Ok(CellValue::Error("#N/A".to_string()))
        }
        1 => {
            // Largest value <= lookup_val (data sorted ascending)
            let mut best: Option<usize> = None;
            for (i, v) in items {
                if compare_values(v, &lookup_val) != std::cmp::Ordering::Greater {
                    best = Some(i);
                }
            }
            match best {
                Some(i) => Ok(CellValue::Number((i + 1) as f64)),
                None => Ok(CellValue::Error("#N/A".to_string())),
            }
        }
        -1 => {
            // Smallest value >= lookup_val (data sorted descending)
            let mut best: Option<usize> = None;
            for (i, v) in items {
                if compare_values(v, &lookup_val) != std::cmp::Ordering::Less {
                    best = Some(i);
                }
            }
            match best {
                Some(i) => Ok(CellValue::Number((i + 1) as f64)),
                None => Ok(CellValue::Error("#N/A".to_string())),
            }
        }
        _ => Ok(CellValue::Error("#N/A".to_string())),
    }
}

pub(crate) fn fn_lookup(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("LOOKUP", args, 2, 3)?;
    let lookup_val = blank_as_zero(ctx.eval_expr(&args[0])?);
    let (lookup_values, _, _) = read_range(&args[1], ctx)?;

    // Find largest value <= lookup_val (assumes sorted ascending)
    let mut best: Option<usize> = None;
    for (i, v) in lookup_values.iter().enumerate() {
        if !matches!(v, CellValue::Empty)
            && compare_values(v, &lookup_val) != std::cmp::Ordering::Greater
        {
            best = Some(i);
        }
    }
    let idx = match best {
        Some(i) => i,
        None => return Ok(CellValue::Error("#N/A".to_string())),
    };

    if args.len() > 2 {
        let (result_values, _, _) = read_range(&args[2], ctx)?;
        if idx < result_values.len() {
            Ok(result_values[idx].clone())
        } else {
            Ok(CellValue::Error("#N/A".to_string()))
        }
    } else {
        Ok(lookup_values[idx].clone())
    }
}

pub(crate) fn holiday_dates(
    args: &[Expr],
    ctx: &mut Evaluator,
) -> Result<std::result::Result<Vec<CivilDate>, CellValue>> {
    if args.len() < 3 {
        return Ok(Ok(Vec::new()));
    }

    let values = argument_values(&args[2], ctx)?;
    ctx.charge_evaluation_work(u64::try_from(values.len()).unwrap_or(u64::MAX))?;
    let mut holidays = Vec::new();
    for value in values {
        if value == CellValue::Empty {
            continue;
        }
        let date = match workday_date(&value, ctx.date_system()) {
            Ok(date) => date,
            Err(error) => return Ok(Err(error)),
        };
        if date.weekday().num_days_from_monday() < 5 {
            holidays.push(date);
        }
    }
    holidays.sort_unstable();
    holidays.dedup();
    Ok(Ok(holidays))
}

pub(crate) fn holiday_serials(
    args: &[Expr],
    ctx: &mut Evaluator,
) -> Result<std::result::Result<Vec<i64>, CellValue>> {
    if args.len() < 3 {
        return Ok(Ok(Vec::new()));
    }
    let values = argument_values(&args[2], ctx)?;
    ctx.charge_evaluation_work(u64::try_from(values.len()).unwrap_or(u64::MAX))?;
    let mut holidays = Vec::new();
    for value in values {
        if value == CellValue::Empty {
            continue;
        }
        match workday_serial(&value, ctx.date_system()) {
            Ok(serial) if is_serial_weekday(serial) => holidays.push(serial),
            Ok(_) => {}
            Err(error) => return Ok(Err(error)),
        }
    }
    holidays.sort_unstable();
    holidays.dedup();
    Ok(Ok(holidays))
}

/// The matcher before its costs and its run were split; it charges the
/// decode work, then the table work, then matches.
pub(crate) fn wildcard_match_with_prepaid(
    text: &str,
    pattern: &str,
    prepaid_decode_bytes: u64,
    ctx: &Evaluator,
) -> Result<bool> {
    let decode_work = u64::try_from(text.len())
        .ok()
        .and_then(|text_bytes| {
            u64::try_from(pattern.len())
                .ok()
                .and_then(|pattern_bytes| text_bytes.checked_add(pattern_bytes))
        })
        .unwrap_or(u64::MAX);
    ctx.charge_match_work(decode_work.saturating_sub(prepaid_decode_bytes))?;

    let text_len = u64::try_from(text.chars().count()).unwrap_or(u64::MAX);
    let pattern_len = wildcard_pattern_token_count(pattern);
    let work = text_len
        .checked_add(1)
        .and_then(|rows| {
            pattern_len
                .checked_add(1)
                .and_then(|cols| rows.checked_mul(cols))
        })
        .unwrap_or(u64::MAX);
    ctx.charge_match_work(work)?;

    let tokens = tokenize_wildcard_pattern(pattern)?;
    debug_assert_eq!(u64::try_from(tokens.len()).unwrap_or(u64::MAX), pattern_len);
    let row_len = tokens
        .len()
        .checked_add(1)
        .ok_or_else(|| Error::Internal("wildcard row length overflow".to_string()))?;
    let mut row = Vec::new();
    row.try_reserve_exact(row_len)
        .map_err(|_| Error::Internal("wildcard row allocation failed".to_string()))?;
    row.resize(row_len, false);
    row[0] = true;
    for index in 1..row_len {
        row[index] = matches!(tokens[index - 1], WildcardToken::Star) && row[index - 1];
    }

    for text_char in text.chars() {
        let mut diagonal = row[0];
        row[0] = false;
        for index in 1..row_len {
            let above = row[index];
            row[index] = match tokens[index - 1] {
                WildcardToken::Star => row[index - 1] || above,
                WildcardToken::AnyOne => diagonal,
                WildcardToken::Literal(pattern_char) => {
                    diagonal && chars_equal_case_insensitive(text_char, pattern_char)
                }
            };
            diagonal = above;
        }
    }

    Ok(row[row_len - 1])
}
