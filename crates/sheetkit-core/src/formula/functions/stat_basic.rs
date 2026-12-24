//! Descriptive statistics: STDEV, PERCENTILE, CORREL, MAXIFS, and others.
//!
//! The order of the additions and divisions is the one that reproduces Excel's
//! last digits, also for large numbers that differ little.

use std::cmp::Ordering;
use std::collections::HashMap;

use crate::cell::CellValue;
use crate::error::{Error, Result};
use crate::formula::ast::Expr;
use crate::formula::eval::{
    finite_number, range_allocation_error, reference_number, ErrorArguments, Evaluator, RangeView,
};
use crate::formula::functions::numbers::Numbers;
use crate::formula::functions::table::{gives_array, repeats, takes, Builtin, Parameter, Unions};
use crate::formula::functions::{
    aligned_segments, check_arg_count, error_code, error_value, is_text, prepare_criteria,
    range_arg, range_of_shape, total, EmptyGaps, Segment,
};
use crate::formula::value::{Mode, Value as FormulaValue};
use crate::utils::decimal::snap15;

/// The function `name` of this family, given in uppercase and without a
/// prefix.
pub(super) fn lookup(name: &str) -> Option<Builtin> {
    use ErrorArguments::Receive;
    use Parameter::{Array, Cells, Reference, Value};
    Some(match name {
        "AVEDEV" => repeats(fn_avedev, &[], &[Cells]),
        "AVERAGEA" => repeats(fn_averagea, &[], &[Cells]),
        "CORREL" => takes(fn_correl, &[Array, Array]).errors(Receive),
        "COVAR" => takes(fn_covariance_p, &[Array, Array]).errors(Receive),
        "COVARIANCE.P" => takes(fn_covariance_p, &[Array, Array]).errors(Receive),
        "COVARIANCE.S" => takes(fn_covariance_s, &[Array, Array]).errors(Receive),
        "DEVSQ" => repeats(fn_devsq, &[], &[Cells]),
        "FISHER" => takes(fn_fisher, &[Value]),
        "FISHERINV" => takes(fn_fisherinv, &[Value]),
        "GEOMEAN" => repeats(fn_geomean, &[], &[Cells]),
        "HARMEAN" => repeats(fn_harmean, &[], &[Cells]),
        "KURT" => repeats(fn_kurt, &[], &[Cells]),
        "MAXA" => repeats(fn_maxa, &[], &[Cells]),
        "MAXIFS" => repeats(fn_maxifs, &[Reference], &[Reference, Value]).errors(Receive),
        "MINA" => repeats(fn_mina, &[], &[Cells]),
        "MINIFS" => repeats(fn_minifs, &[Reference], &[Reference, Value]).errors(Receive),
        "MODE" => repeats(fn_mode_sngl, &[], &[Array]).errors(Receive),
        "MODE.MULT" => gives_array(mode_mult, &[], &[Array]).errors(Receive),
        "MODE.SNGL" => repeats(fn_mode_sngl, &[], &[Array]).errors(Receive),
        "PEARSON" => takes(fn_correl, &[Array, Array]).errors(Receive),
        "PERCENTILE" => takes(fn_percentile, &[Cells, Value]).errors(Receive),
        "PERCENTILE.EXC" => takes(fn_percentile_exc, &[Cells, Value]).errors(Receive),
        "PERCENTILE.INC" => takes(fn_percentile, &[Cells, Value]).errors(Receive),
        "PERCENTRANK" => takes(fn_percentrank, &[Cells, Value, Value]).errors(Receive),
        "PERCENTRANK.EXC" => takes(fn_percentrank_exc, &[Cells, Value, Value]).errors(Receive),
        "PERCENTRANK.INC" => takes(fn_percentrank, &[Cells, Value, Value]).errors(Receive),
        "PERMUT" => takes(fn_permut, &[Value, Value]),
        "PERMUTATIONA" => takes(fn_permutationa, &[Value, Value]),
        "PROB" => takes(fn_prob, &[Array, Array, Value, Value]).errors(Receive),
        "QUARTILE" => takes(fn_quartile, &[Cells, Value]).errors(Receive),
        "QUARTILE.EXC" => takes(fn_quartile_exc, &[Cells, Value]).errors(Receive),
        "QUARTILE.INC" => takes(fn_quartile, &[Cells, Value]).errors(Receive),
        "RANK" => takes(fn_rank_eq, &[Value, Reference, Value])
            .errors(Receive)
            .unions(Unions::Values),
        "RANK.AVG" => takes(fn_rank_avg, &[Value, Reference, Value])
            .errors(Receive)
            .unions(Unions::Values),
        "RANK.EQ" => takes(fn_rank_eq, &[Value, Reference, Value])
            .errors(Receive)
            .unions(Unions::Values),
        "RSQ" => takes(fn_rsq, &[Array, Array]).errors(Receive),
        "SKEW" => repeats(fn_skew, &[], &[Cells]),
        "SKEW.P" => repeats(fn_skew_p, &[], &[Cells]),
        "STANDARDIZE" => takes(fn_standardize, &[Value, Value, Value]),
        "STDEV" => repeats(fn_stdev, &[], &[Cells]),
        "STDEV.P" => repeats(fn_stdevp, &[], &[Cells]),
        "STDEV.S" => repeats(fn_stdev, &[], &[Cells]),
        "STDEVA" => repeats(fn_stdeva, &[], &[Cells]),
        "STDEVP" => repeats(fn_stdevp, &[], &[Cells]),
        "STDEVPA" => repeats(fn_stdevpa, &[], &[Cells]),
        "TRIMMEAN" => takes(fn_trimmean, &[Cells, Value]).errors(Receive),
        "VAR" => repeats(fn_var, &[], &[Cells]),
        "VAR.P" => repeats(fn_varp, &[], &[Cells]),
        "VAR.S" => repeats(fn_var, &[], &[Cells]),
        "VARA" => repeats(fn_vara, &[], &[Cells]),
        "VARP" => repeats(fn_varp, &[], &[Cells]),
        "VARPA" => repeats(fn_varpa, &[], &[Cells]),
        _ => return None,
    })
}

/// VAR and its relatives subtract sums of squares only when the squared
/// deviations are more than this part of the squares.
const MIN_DEVIATIONS: f64 = 0.01;
/// The variance must also be more than this part of the mean.
const MIN_VARIANCE: f64 = 0.001;
/// Largest argument of PERMUT and PERMUTATIONA.
const MAX_ITEMS: f64 = 2_147_483_646.0;
/// Factors after which a number of permutations has passed every finite `f64`.
const MAX_FACTORS: f64 = 1_024.0;
/// Digits of PERCENTRANK without its last argument.
const DEFAULT_SIGNIFICANCE: f64 = 3.0;

/// The cell error `code` as an error of the evaluation.
fn formula_error(code: &str) -> Error {
    Error::FormulaError(code.to_string())
}

/// The cell error `code` as a result.
fn error_result(code: &str) -> Result<CellValue> {
    Ok(CellValue::Error(code.to_string()))
}

/// The sum of `numbers` in their order.
fn sum(numbers: impl Iterator<Item = f64>) -> f64 {
    numbers.fold(0.0, |sum, number| sum + number)
}

fn mean(numbers: &Numbers) -> f64 {
    sum(numbers.iter()) / numbers.len() as f64
}

/// The sum of the squared deviations of `numbers` from their mean.
fn squared_deviations(numbers: &Numbers) -> f64 {
    let mean = mean(numbers);
    sum(numbers.iter().map(|x| (x - mean) * (x - mean)))
}

/// Whether `arg` is a reference or an array, whose text and logical values do
/// not count like those given directly.
fn is_list(arg: &Expr) -> bool {
    matches!(arg, Expr::Range { .. } | Expr::CellRef(_) | Expr::Array(_))
}

/// What a function does with the numbers of its arguments.
type Statistic = fn(&Numbers) -> Result<CellValue>;

/// The result of `statistic`, which goes through the `numbers` up to four times. Charges
/// that for the repeated ones, which cost little when they are read.
fn apply(statistic: Statistic, numbers: &Numbers, ctx: &Evaluator) -> Result<CellValue> {
    ctx.charge_match_work(numbers.repeated_count().saturating_mul(3))?;
    statistic(numbers)
}

/// Applies `statistic` to the numbers among the arguments of `name`.
fn of_numbers(
    name: &str,
    args: &[Expr],
    ctx: &mut Evaluator,
    statistic: Statistic,
) -> Result<CellValue> {
    check_arg_count(name, args, 1, 255)?;
    apply(statistic, &ctx.numbers(args)?, ctx)
}

/// The number that a cell counts as in AVERAGEA and its relatives: text is 0.
fn cell_number(value: &CellValue) -> Option<f64> {
    match value {
        CellValue::Bool(truth) => Some(f64::from(u8::from(*truth))),
        CellValue::Formula {
            result: Some(result),
            ..
        } => cell_number(result),
        value if is_text(value) => Some(0.0),
        value => reference_number(value),
    }
}

/// Applies `statistic` to the values among the arguments of `name`: text and
/// logical values of cells count, those in arrays do not, except that
/// `counts_array_text` makes the text of an array 0.
fn of_values(
    name: &str,
    args: &[Expr],
    ctx: &mut Evaluator,
    counts_array_text: bool,
    statistic: Statistic,
) -> Result<CellValue> {
    check_arg_count(name, args, 1, 255)?;
    let mut numbers = Numbers::default();
    for arg in args {
        let resolved = ctx.resolve_index(arg)?;
        let arg = resolved.as_deref().unwrap_or(arg);
        if !is_list(arg) {
            numbers.push(ctx.eval_number(arg)?)?;
            continue;
        }
        let is_array = matches!(arg, Expr::Array(_));
        let view = range_arg(arg, ctx)?;
        numbers.push_view(&view, |value| match (error_code(value), is_array) {
            (Some(code), _) => Err(formula_error(code)),
            (None, true) if counts_array_text && is_text(value) => Ok(Some(0.0)),
            (None, true) => Ok(reference_number(value)),
            (None, false) => Ok(cell_number(value)),
        })?;
    }
    apply(statistic, &numbers, ctx)
}

/// Makes room in `numbers` for `count` more.
fn reserve(numbers: &mut Vec<f64>, count: u64) -> Result<()> {
    numbers
        .try_reserve(usize::try_from(count).unwrap_or(usize::MAX))
        .map_err(|_| range_allocation_error())
}

/// AVEDEV(number1, \[number2\], ...) - mean distance from the mean
fn fn_avedev(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_numbers("AVEDEV", args, ctx, |numbers| {
        if numbers.is_empty() {
            return error_result("#NUM!");
        }
        let mean = mean(numbers);
        let distances = sum(numbers.iter().map(|x| (x - mean).abs()));
        Ok(finite_number(distances / numbers.len() as f64))
    })
}

/// DEVSQ(number1, \[number2\], ...) - sum of squared deviations
fn fn_devsq(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_numbers("DEVSQ", args, ctx, |numbers| {
        if numbers.is_empty() {
            return error_result("#NUM!");
        }
        Ok(finite_number(squared_deviations(numbers)))
    })
}

/// GEOMEAN(number1, \[number2\], ...) - geometric mean of numbers above 0
fn fn_geomean(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_numbers("GEOMEAN", args, ctx, |numbers| {
        if numbers.is_empty() || numbers.stored().iter().any(|&x| x <= 0.0) {
            return error_result("#NUM!");
        }
        let count = numbers.len() as f64;
        let estimate = (sum(numbers.iter().map(|x| x.ln())) / count).exp();
        // One step that removes the rounding error of the logarithms.
        let product = numbers
            .iter()
            .fold(1.0, |product, x| product * (x / estimate));
        let correction = estimate * (product - 1.0) / count;
        let is_small = correction.abs() < estimate * 1e-6;
        Ok(finite_number(if is_small {
            estimate + correction
        } else {
            estimate
        }))
    })
}

/// HARMEAN(number1, \[number2\], ...) - harmonic mean of numbers above 0
fn fn_harmean(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_numbers("HARMEAN", args, ctx, |numbers| {
        if numbers.is_empty() {
            return error_result("#N/A");
        }
        if numbers.stored().iter().any(|&x| x <= 0.0) {
            return error_result("#NUM!");
        }
        let reciprocals = sum(numbers.iter().map(|x| 1.0 / x));
        Ok(finite_number(1.0 / (reciprocals / numbers.len() as f64)))
    })
}

/// The sum of the `power`s of the distances from the mean in units of the
/// standard deviation, or `None` when that is 0 or no finite number.
fn standardized(numbers: &Numbers, divisor: f64, power: fn(f64) -> f64) -> Option<f64> {
    let mean = mean(numbers);
    let deviation = (squared_deviations(numbers) / divisor).sqrt();
    let is_usable = deviation > 0.0 && deviation.is_finite();
    is_usable.then(|| sum(numbers.iter().map(|x| power((x - mean) / deviation))))
}

fn cube(z: f64) -> f64 {
    z * z * z
}

/// KURT(number1, \[number2\], ...) - excess kurtosis of a sample
fn fn_kurt(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_numbers("KURT", args, ctx, |numbers| {
        let n = numbers.len() as f64;
        if n < 4.0 {
            return error_result("#DIV/0!");
        }
        let Some(sum) = standardized(numbers, n - 1.0, |z| (z * z) * (z * z)) else {
            return error_result("#DIV/0!");
        };
        let scale = n * (n + 1.0) / ((n - 1.0) * (n - 2.0) * (n - 3.0));
        let normal = 3.0 * (n - 1.0) * (n - 1.0) / ((n - 2.0) * (n - 3.0));
        Ok(finite_number(scale * sum - normal))
    })
}

/// SKEW(number1, \[number2\], ...) - skewness of a sample
fn fn_skew(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_numbers("SKEW", args, ctx, |numbers| {
        let n = numbers.len() as f64;
        if n < 3.0 {
            return error_result("#DIV/0!");
        }
        match standardized(numbers, n - 1.0, cube) {
            Some(sum) => Ok(finite_number(n / ((n - 1.0) * (n - 2.0)) * sum)),
            None => error_result("#DIV/0!"),
        }
    })
}

/// SKEW.P(number1, \[number2\], ...) - skewness of a population
fn fn_skew_p(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_numbers("SKEW.P", args, ctx, |numbers| {
        let n = numbers.len() as f64;
        if n < 3.0 {
            return error_result("#DIV/0!");
        }
        match standardized(numbers, n, cube) {
            Some(sum) => Ok(finite_number(sum / n)),
            None => error_result("#DIV/0!"),
        }
    })
}

/// AVERAGEA(value1, \[value2\], ...) - mean of numbers, text as 0, and logical
/// values
fn fn_averagea(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_values("AVERAGEA", args, ctx, true, |numbers| {
        if numbers.is_empty() {
            return error_result("#DIV/0!");
        }
        Ok(finite_number(total(numbers) / numbers.len() as f64))
    })
}

/// MAXA(value1, \[value2\], ...) - largest value, 0 without any
fn fn_maxa(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_values("MAXA", args, ctx, false, |numbers| {
        let largest = numbers.stored().iter().copied().reduce(f64::max);
        Ok(CellValue::Number(largest.unwrap_or(0.0)))
    })
}

/// MINA(value1, \[value2\], ...) - smallest value, 0 without any
fn fn_mina(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_values("MINA", args, ctx, false, |numbers| {
        let smallest = numbers.stored().iter().copied().reduce(f64::min);
        Ok(CellValue::Number(smallest.unwrap_or(0.0)))
    })
}

/// The variance of a sample, or of a population. Excel subtracts the squared sum
/// from the sum of squares, and takes the deviations from the mean when they are
/// small. Both limits are derived from measured results.
pub(super) fn variance(numbers: &Numbers, is_sample: bool) -> Option<f64> {
    let n = numbers.len() as f64;
    let divisor = if is_sample { n - 1.0 } else { n };
    if divisor < 1.0 {
        return None;
    }
    let deviations = squared_deviations(numbers);
    let squares = sum(numbers.iter().map(|x| x * x));
    if !squares.is_finite() {
        // Excel adds the squares also where the deviations are small.
        return Some(squares);
    }
    let total = sum(numbers.iter());
    let is_small = deviations <= MIN_DEVIATIONS * squares
        || deviations / divisor <= MIN_VARIANCE * (total / n).abs();
    if is_small {
        return Some(deviations / divisor);
    }
    Some(if is_sample {
        (squares - total * total / n) / divisor
    } else {
        (n * squares - total * total) / (n * n)
    })
}

fn variance_result(
    numbers: &Numbers,
    is_sample: bool,
    finish: fn(f64) -> f64,
) -> Result<CellValue> {
    match variance(numbers, is_sample) {
        Some(variance) => Ok(finite_number(finish(variance))),
        None => error_result("#DIV/0!"),
    }
}

fn var_of(numbers: &Numbers) -> Result<CellValue> {
    variance_result(numbers, true, |variance| variance)
}

fn varp_of(numbers: &Numbers) -> Result<CellValue> {
    variance_result(numbers, false, |variance| variance)
}

fn stdev_of(numbers: &Numbers) -> Result<CellValue> {
    variance_result(numbers, true, f64::sqrt)
}

fn stdevp_of(numbers: &Numbers) -> Result<CellValue> {
    variance_result(numbers, false, f64::sqrt)
}

/// VAR(number1, \[number2\], ...) - variance of a sample; also VAR.S
fn fn_var(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_numbers("VAR", args, ctx, var_of)
}

/// VARP(number1, \[number2\], ...) - variance of a population; also VAR.P
fn fn_varp(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_numbers("VARP", args, ctx, varp_of)
}

/// VARA(value1, \[value2\], ...) - VAR with the text and logical values of cells
fn fn_vara(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_values("VARA", args, ctx, false, var_of)
}

/// VARPA(value1, \[value2\], ...) - VARP with the text and logical values of
/// cells
fn fn_varpa(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_values("VARPA", args, ctx, false, varp_of)
}

/// STDEV(number1, \[number2\], ...) - standard deviation of a sample; also
/// STDEV.S
fn fn_stdev(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_numbers("STDEV", args, ctx, stdev_of)
}

/// STDEVP(number1, \[number2\], ...) - standard deviation of a population; also
/// STDEV.P
fn fn_stdevp(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_numbers("STDEVP", args, ctx, stdevp_of)
}

/// STDEVA(value1, \[value2\], ...) - STDEV with the text and logical values of
/// cells
fn fn_stdeva(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_values("STDEVA", args, ctx, false, stdev_of)
}

/// STDEVPA(value1, \[value2\], ...) - STDEVP with the text and logical values of
/// cells
fn fn_stdevpa(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_values("STDEVPA", args, ctx, false, stdevp_of)
}

/// One of the two lists of CORREL and PROB. An omitted argument and a blank cell
/// alone are #VALUE!, and an error value alone is returned as `Err`.
fn list_arg(arg: &Expr, ctx: &mut Evaluator) -> Result<RangeView> {
    let view = range_arg(arg, ctx)?;
    if view.len() == 1 {
        let value = view.get(0);
        if let Some(code) = error_code(value) {
            return Err(formula_error(code));
        }
        if matches!(value, CellValue::Empty) {
            return Err(formula_error("#VALUE!"));
        }
    }
    Ok(view)
}

/// The numbers at the same places of `first` and `second`, without the places
/// where one of them has none. The first error value is returned as `Err`.
fn number_pairs(
    first: &RangeView,
    second: &RangeView,
    ctx: &Evaluator,
) -> Result<(Numbers, Numbers)> {
    ctx.charge_written_out(first.repeated_count().min(second.repeated_count()))?;
    let count = first.non_empty_count().min(second.non_empty_count());
    let mut pairs = (Vec::new(), Vec::new());
    reserve(&mut pairs.0, count)?;
    reserve(&mut pairs.1, count)?;
    let mut left = first.non_empty().peekable();
    let mut right = second.non_empty().peekable();
    loop {
        let offset = match (left.peek(), right.peek()) {
            (Some((a, _)), Some((b, _))) => *a.min(b),
            (Some((a, _)), None) => *a,
            (None, Some((b, _))) => *b,
            (None, None) => return Ok((pairs.0.into(), pairs.1.into())),
        };
        let x = left
            .next_if(|(at, _)| *at == offset)
            .map(|(_, value)| value);
        let y = right
            .next_if(|(at, _)| *at == offset)
            .map(|(_, value)| value);
        if let Some(code) = [x, y].into_iter().flatten().find_map(error_code) {
            return Err(formula_error(code));
        }
        if let (Some(x), Some(y)) = (x.and_then(reference_number), y.and_then(reference_number)) {
            pairs.0.push(x);
            pairs.1.push(y);
        }
    }
}

/// The two lists of CORREL and its relatives, of the same length.
fn paired_args(name: &str, args: &[Expr], ctx: &mut Evaluator) -> Result<(Numbers, Numbers)> {
    check_arg_count(name, args, 2, 2)?;
    let first = list_arg(&args[0], ctx)?;
    let second = list_arg(&args[1], ctx)?;
    if first.len() != second.len() {
        return Err(formula_error("#N/A"));
    }
    number_pairs(&first, &second, ctx)
}

/// The sum of the products of the deviations of `x` and `y` from their means.
fn deviation_products(x: &Numbers, y: &Numbers) -> f64 {
    let (mean_x, mean_y) = (mean(x), mean(y));
    sum(x
        .iter()
        .zip(y.iter())
        .map(|(x, y)| (x - mean_x) * (y - mean_y)))
}

/// The correlation of `x` and `y` from sums that are divided by `divisor`:
/// `None` without variation, and no number when a sum is not finite.
fn correlation(x: &Numbers, y: &Numbers, divisor: f64) -> Option<f64> {
    let deviation = |numbers| (squared_deviations(numbers) / divisor).sqrt();
    let scale = deviation(x) * deviation(y);
    if scale.is_infinite() {
        return Some(f64::NAN);
    }
    (scale != 0.0).then(|| deviation_products(x, y) / divisor / scale)
}

/// CORREL(array1, array2) - correlation coefficient; also PEARSON
fn fn_correl(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let (x, y) = paired_args("CORREL", args, ctx)?;
    let n = x.len() as f64;
    if n < 2.0 {
        return error_result("#DIV/0!");
    }
    match correlation(&x, &y, n) {
        Some(correlation) => Ok(finite_number(correlation)),
        None => error_result("#DIV/0!"),
    }
}

/// RSQ(known_y's, known_x's) - square of the correlation coefficient
fn fn_rsq(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let (y, x) = paired_args("RSQ", args, ctx)?;
    let n = x.len() as f64;
    if n < 2.0 {
        return error_result("#DIV/0!");
    }
    match correlation(&x, &y, n - 1.0) {
        Some(correlation) => Ok(finite_number(correlation * correlation)),
        None => error_result("#DIV/0!"),
    }
}

/// COVARIANCE.P(array1, array2) - covariance of a population; also COVAR
fn fn_covariance_p(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let (x, y) = paired_args("COVARIANCE.P", args, ctx)?;
    if x.is_empty() {
        return error_result("#DIV/0!");
    }
    Ok(finite_number(deviation_products(&x, &y) / x.len() as f64))
}

/// COVARIANCE.S(array1, array2) - covariance of a sample
fn fn_covariance_s(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let (x, y) = paired_args("COVARIANCE.S", args, ctx)?;
    let n = x.len() as f64;
    if n < 2.0 {
        return error_result("#DIV/0!");
    }
    Ok(finite_number(deviation_products(&x, &y) / (n - 1.0)))
}

/// The number at the 1-based `position` of the `numbers` in ascending order, between
/// two of them in proportion; #NUM! before the first and after the last one.
fn at_position(numbers: Numbers, position: f64) -> Result<CellValue> {
    let last = numbers.len() as f64;
    if !(position >= 1.0 && position <= last) {
        return error_result("#NUM!");
    }
    let whole = position.trunc();
    let Some((low, high)) = numbers.into_ranked(whole as u64 - 1)? else {
        return error_result("#NUM!");
    };
    let high = high.unwrap_or(low);
    Ok(finite_number(low + (position - whole) * (high - low)))
}

/// The number below which the part `k` of `numbers` lies. The parts 0 and 1 are
/// the smallest and the largest number, or lie outside the numbers when
/// `is_exclusive` is set.
fn percentile(numbers: Numbers, k: f64, is_exclusive: bool) -> Result<CellValue> {
    if numbers.is_empty() || !(0.0..=1.0).contains(&k) {
        return error_result("#NUM!");
    }
    let n = numbers.len() as f64;
    let position = if is_exclusive {
        k * (n + 1.0)
    } else {
        k * (n - 1.0) + 1.0
    };
    at_position(numbers, position)
}

/// The last argument of PERCENTILE, QUARTILE, or TRIMMEAN, which is evaluated
/// first, and the numbers of the first one.
fn numbers_and_part(name: &str, args: &[Expr], ctx: &mut Evaluator) -> Result<(Numbers, f64)> {
    check_arg_count(name, args, 2, 2)?;
    let part = ctx.eval_number(&args[1])?;
    Ok((ctx.numbers(&args[..1])?, part))
}

/// PERCENTILE(array, k) - number below which the part k lies, from the smallest
/// (0) to the largest number (1); also PERCENTILE.INC
fn fn_percentile(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let (numbers, k) = numbers_and_part("PERCENTILE", args, ctx)?;
    percentile(numbers, k, false)
}

/// PERCENTILE.EXC(array, k) - like PERCENTILE, with 0 and 1 outside the numbers
fn fn_percentile_exc(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let (numbers, k) = numbers_and_part("PERCENTILE.EXC", args, ctx)?;
    percentile(numbers, k, true)
}

/// QUARTILE(array, quart) - quartile, minimum (0), or maximum (4); also
/// QUARTILE.INC
fn fn_quartile(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let (numbers, quart) = numbers_and_part("QUARTILE", args, ctx)?;
    if quart < 0.0 {
        return error_result("#NUM!");
    }
    percentile(numbers, quart.trunc() / 4.0, false)
}

/// QUARTILE.EXC(array, quart) - quartile 1, 2, or 3 as PERCENTILE.EXC gives it
fn fn_quartile_exc(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let (numbers, quart) = numbers_and_part("QUARTILE.EXC", args, ctx)?;
    percentile(numbers, quart.trunc() / 4.0, true)
}

/// TRIMMEAN(array, percent) - mean without the smallest and the largest numbers,
/// the same number of both, together at most `percent` of all
fn fn_trimmean(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let (numbers, percent) = numbers_and_part("TRIMMEAN", args, ctx)?;
    if numbers.is_empty() || !(0.0..1.0).contains(&percent) {
        return error_result("#NUM!");
    }
    let count = numbers.len();
    let excluded = (count as f64 * percent / 2.0) as u64;
    let kept = count.saturating_sub(excluded.saturating_mul(2));
    let mut limits = [0.0; 2];
    for (limit, index) in limits.iter_mut().zip([excluded, excluded + kept - 1]) {
        match numbers.try_clone()?.into_ranked(index)? {
            Some((number, _)) => *limit = number,
            None => return error_result("#NUM!"),
        }
    }
    let [smallest, largest] = limits;
    let count_below = |limit: f64| {
        let numbers = numbers.occurrences();
        let below = numbers.filter(|(number, _)| number.total_cmp(&limit).is_lt());
        below.map(|(_, times)| times).sum::<u64>()
    };
    // Of the numbers equal to a limit the first ones count as smaller.
    let mut excluded_equal = excluded.saturating_sub(count_below(smallest));
    let mut kept_equal = (excluded + kept).saturating_sub(count_below(largest));
    // The numbers are added in the order of the argument.
    let total = sum(numbers.iter().filter(|number| {
        let is_after = match number.total_cmp(&smallest) {
            Ordering::Equal if excluded_equal > 0 => {
                excluded_equal -= 1;
                false
            }
            order => order.is_ge(),
        };
        let is_before = match number.total_cmp(&largest) {
            Ordering::Equal if kept_equal > 0 => {
                kept_equal -= 1;
                true
            }
            order => order.is_lt(),
        };
        is_after && is_before
    }));
    Ok(finite_number(total / kept as f64))
}

/// The part of the numbers below the second argument, cut after the digits that
/// the third one gives.
fn percent_rank(
    name: &str,
    args: &[Expr],
    ctx: &mut Evaluator,
    is_exclusive: bool,
) -> Result<CellValue> {
    check_arg_count(name, args, 2, 3)?;
    let x = ctx.eval_number(&args[1])?;
    let significance = match args.get(2) {
        None | Some(Expr::Missing) => DEFAULT_SIGNIFICANCE,
        Some(arg) => ctx.eval_number(arg)?.trunc(),
    };
    let numbers = ctx.numbers(&args[..1])?;
    let smaller = || numbers.occurrences().filter(|(number, _)| *number < x);
    let below: u64 = smaller().map(|(_, times)| times).sum();
    let others = numbers.stored().iter().filter(|number| **number >= x);
    let Some(next) = others.copied().min_by(f64::total_cmp) else {
        return error_result("#N/A");
    };
    if below == 0 && next != x {
        return error_result("#N/A");
    }
    if numbers.len() == 1 {
        return Ok(CellValue::Number(1.0));
    }
    if significance < 1.0 {
        return error_result("#NUM!");
    }
    let scale = 10f64.powf(significance);
    if scale.is_infinite() {
        return error_result("#DIV/0!");
    }
    let n = numbers.len() as f64;
    let (first, divisor) = if is_exclusive {
        (1.0, n + 1.0)
    } else {
        (0.0, n - 1.0)
    };
    let rank = below as f64 + first;
    let previous = smaller().map(|(number, _)| number).max_by(f64::total_cmp);
    let part = match previous {
        Some(previous) if next != x => {
            let distance = (x - previous) / (next - previous);
            (rank - 1.0 + distance) / divisor
        }
        _ => rank / divisor,
    };
    Ok(finite_number(snap15(part * scale).floor() / scale))
}

/// PERCENTRANK(array, x, \[significance\]) - part of the numbers below x, from 0
/// to 1; also PERCENTRANK.INC
fn fn_percentrank(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    percent_rank("PERCENTRANK", args, ctx, false)
}

/// PERCENTRANK.EXC(array, x, \[significance\]) - like PERCENTRANK, without 0 and 1
fn fn_percentrank_exc(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    percent_rank("PERCENTRANK.EXC", args, ctx, true)
}

/// The rank of the first argument among the cells of the second one, and how
/// many cells have it. `None` when no cell does.
fn rank(name: &str, args: &[Expr], ctx: &mut Evaluator) -> Result<Option<(u64, u64)>> {
    check_arg_count(name, args, 2, 3)?;
    let number = ctx.eval_number(&args[0])?;
    let is_ascending = match args.get(2) {
        None => false,
        Some(arg) => {
            let order = ctx.eval_expr(arg)?;
            if is_text(&order) {
                return Err(formula_error("#VALUE!"));
            }
            ctx.number(&order)? != 0.0
        }
    };
    let (mut before, mut equal) = (0, 0);
    for (other, times) in ctx.numbers(&args[1..2])?.occurrences() {
        if other == number {
            equal += times;
        } else if (other < number) == is_ascending {
            before += times;
        }
    }
    Ok((equal > 0).then_some((before + 1, equal)))
}

/// RANK.EQ(number, ref, \[order\]) - rank from the largest number, or from the
/// smallest one when `order` is not 0; equal numbers have the best rank; also RANK
fn fn_rank_eq(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    match rank("RANK.EQ", args, ctx)? {
        Some((rank, _)) => Ok(CellValue::Number(rank as f64)),
        None => error_result("#N/A"),
    }
}

/// RANK.AVG(number, ref, \[order\]) - RANK.EQ with the mean rank for equal numbers
fn fn_rank_avg(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    match rank("RANK.AVG", args, ctx)? {
        Some((rank, equal)) => Ok(CellValue::Number(rank as f64 + (equal - 1) as f64 / 2.0)),
        None => error_result("#N/A"),
    }
}

/// The number that `better` chooses among the cells of the first argument whose
/// counterparts match all criteria, 0 when there is none. Only an error value
/// among those cells is a result.
fn best_match(
    name: &str,
    args: &[Expr],
    ctx: &mut Evaluator,
    better: fn(f64, f64) -> f64,
) -> Result<CellValue> {
    check_arg_count(name, args, 3, 255)?;
    if args.len().is_multiple_of(2) {
        return error_result("#VALUE!");
    }
    let (values, shape) = range_of_shape(&args[0], None, ctx)?;
    let mut ranges = Vec::new();
    let mut criteria = Vec::new();
    let mut gaps = EmptyGaps::new();
    for pair in args[1..].as_chunks::<2>().0 {
        let (range, _) = range_of_shape(&pair[0], Some(shape), ctx)?;
        let criterion = ctx.eval_expr(&pair[1])?;
        let criterion = prepare_criteria(criterion, ctx)?;
        gaps.push(range.len(), &criterion);
        ranges.push(range);
        criteria.push(criterion);
    }
    let views: Vec<_> = std::iter::once(&values).chain(&ranges).collect();
    let mut best: Option<f64> = None;
    let mut segments = aligned_segments(&views, values.len());
    while let Some(segment) = segments.next() {
        match segment {
            Segment::Point(index) => {
                if !segments.criteria_match(1, &ranges, &criteria, index, ctx)? {
                    continue;
                }
                let value = segments.value(0, index);
                if let Some(error) = error_value(value) {
                    return Ok(error);
                }
                if let Some(number) = reference_number(value) {
                    best = Some(best.map_or(number, |best| better(best, number)));
                }
            }
            Segment::Gap { start, len } => {
                gaps.matches(ctx, start, len)?;
            }
        }
    }
    Ok(CellValue::Number(best.unwrap_or(0.0)))
}

/// MAXIFS(max_range, criteria_range1, criteria1, ...) - largest matching number
fn fn_maxifs(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    best_match("MAXIFS", args, ctx, f64::max)
}

/// MINIFS(min_range, criteria_range1, criteria1, ...) - smallest matching number
fn fn_minifs(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    best_match("MINIFS", args, ctx, f64::min)
}

/// The numbers that occur most often, at least twice, in the order of their
/// first places. Text and logical values given directly do not count; an
/// omitted argument and a blank cell alone are #VALUE!. An error value alone
/// comes before those in ranges.
fn modes(name: &str, args: &[Expr], ctx: &mut Evaluator) -> Result<Vec<f64>> {
    check_arg_count(name, args, 1, 255)?;
    let mut views = Vec::new();
    for arg in args {
        let view = range_arg(arg, ctx)?;
        if view.len() == 1 && !matches!(arg, Expr::Array(_)) {
            let value = view.get(0);
            if let Some(code) = error_code(value) {
                return Err(formula_error(code));
            }
            if matches!(value, CellValue::Empty) {
                return Err(formula_error("#VALUE!"));
            }
        }
        views.push(view);
    }
    let mut numbers = Numbers::default();
    for view in &views {
        numbers.push_view(view, |value| match error_code(value) {
            Some(code) => Err(formula_error(code)),
            None => Ok(reference_number(value)),
        })?;
    }
    // Adding 0 turns -0 into 0.
    let key_of = |number: f64| (number + 0.0).to_bits();
    let mut counts: HashMap<u64, u64> = HashMap::new();
    for (number, times) in numbers.occurrences() {
        counts
            .try_reserve(1)
            .map_err(|_| range_allocation_error())?;
        *counts.entry(key_of(number)).or_default() += times;
    }
    let most = counts.values().copied().max().unwrap_or(0);
    if most < 2 {
        return Err(formula_error("#N/A"));
    }
    // Removing the count keeps every number once.
    let first_places = numbers.stored().iter().copied().filter(|&number| {
        counts.get(&key_of(number)) == Some(&most) && {
            counts.remove(&key_of(number));
            true
        }
    });
    Ok(first_places.collect())
}

/// MODE.SNGL(number1, \[number2\], ...) - first of the most frequent numbers;
/// also MODE
fn fn_mode_sngl(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    match modes("MODE.SNGL", args, ctx)?.first() {
        Some(&mode) => Ok(CellValue::Number(mode)),
        None => error_result("#N/A"),
    }
}

/// MODE.MULT(number1, \[number2\], ...) - column of the most frequent numbers
fn mode_mult(args: &[Expr], ctx: &mut Evaluator, _: Mode) -> Result<FormulaValue> {
    let modes = modes("MODE.MULT", args, ctx)?;
    let mut array = ctx.new_array(modes.len(), modes.len(), 1)?;
    array.extend(modes.into_iter().map(CellValue::Number))?;
    array.finish().map(FormulaValue::Array)
}

/// PERMUT(number, number_chosen) - ordered selections without repetition
fn fn_permut(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("PERMUT", args, 2, 2)?;
    let items = ctx.eval_number(&args[0])?;
    let chosen = ctx.eval_number(&args[1])?;
    if items < 0.0 || chosen < 0.0 {
        return error_result("#NUM!");
    }
    let (items, chosen) = (items.trunc(), chosen.trunc());
    if items > MAX_ITEMS || chosen > items {
        return error_result("#NUM!");
    }
    ctx.charge_evaluation_work(chosen.min(MAX_FACTORS) as u64)?;
    let mut factor = items - chosen;
    let mut result = 1.0;
    while factor < items && f64::is_finite(result) {
        factor += 1.0;
        result *= factor;
    }
    Ok(finite_number(result))
}

/// PERMUTATIONA(number, number_chosen) - ordered selections with repetition
fn fn_permutationa(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("PERMUTATIONA", args, 2, 2)?;
    let items = ctx.eval_number(&args[0])?;
    let chosen = ctx.eval_number(&args[1])?.trunc();
    if items < 0.0 || chosen < 0.0 || items.trunc() > MAX_ITEMS || chosen > MAX_ITEMS {
        return error_result("#NUM!");
    }
    Ok(finite_number(items.trunc().powf(chosen)))
}

/// FISHER(x) - Fisher transformation of a number between -1 and 1
fn fn_fisher(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("FISHER", args, 1, 1)?;
    let x = ctx.eval_number(&args[0])?;
    if x <= -1.0 || x >= 1.0 {
        return error_result("#NUM!");
    }
    Ok(finite_number(0.5 * ((1.0 + x) / (1.0 - x)).ln()))
}

/// FISHERINV(y) - number whose Fisher transformation is y
fn fn_fisherinv(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("FISHERINV", args, 1, 1)?;
    let power = (2.0 * ctx.eval_number(&args[0])?).exp();
    Ok(CellValue::Number(if power.is_infinite() {
        1.0
    } else {
        (power - 1.0) / (power + 1.0)
    }))
}

/// STANDARDIZE(x, mean, standard_dev) - distance from the mean in standard
/// deviations
fn fn_standardize(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("STANDARDIZE", args, 3, 3)?;
    let x = ctx.eval_number(&args[0])?;
    let mean = ctx.eval_number(&args[1])?;
    let deviation = ctx.eval_number(&args[2])?;
    if deviation <= 0.0 {
        return error_result("#NUM!");
    }
    let distance = (x - mean) / deviation;
    Ok(finite_number(if distance.is_subnormal() {
        0.0
    } else {
        distance
    }))
}

/// PROB(x_range, prob_range, lower_limit, \[upper_limit\]) - probability of the
/// values from the lower to the upper limit, or of the lower one alone
fn fn_prob(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("PROB", args, 3, 4)?;
    let first = list_arg(&args[0], ctx)?;
    let second = list_arg(&args[1], ctx)?;
    let lower = ctx.eval_number(&args[2])?;
    let upper = match args.get(3) {
        None | Some(Expr::Missing) => lower,
        Some(arg) => ctx.eval_number(arg)?,
    };
    if first.len() != second.len() {
        return error_result("#N/A");
    }
    for list in [&first, &second] {
        if let Some(error) = list.non_empty().find_map(|(_, value)| error_value(value)) {
            return Ok(error);
        }
    }
    let (values, probabilities) = number_pairs(&first, &second, ctx)?;
    if values.is_empty() {
        return error_result("#DIV/0!");
    }
    // Excel does not check the single numbers, only their sum with 15 digits.
    if snap15(sum(probabilities.iter())) != 1.0 {
        return error_result("#NUM!");
    }
    let chosen = values
        .iter()
        .zip(probabilities.iter())
        .filter(|(value, _)| (lower..=upper).contains(value));
    Ok(finite_number(sum(chosen.map(|(_, p)| p))))
}
