//! Math formula functions: SUMIF, SUMIFS, ROUNDUP, ROUNDDOWN, CEILING, FLOOR,
//! SIGN, RAND, RANDBETWEEN, PI, LOG, LOG10, LN, EXP, PRODUCT, QUOTIENT, FACT.

use crate::cell::CellValue;
use crate::error::Result;
use crate::formula::ast::Expr;
use crate::formula::eval::{reference_number, Evaluator, RangeView};
use crate::formula::functions::conversion::{checked_trunc_i32_in, checked_trunc_i64};
use crate::formula::functions::{
    aligned_segments, check_arg_count, error_value, matches_prepared_criteria, prepare_criteria,
    range_arg, range_of_shape, value_range, EmptyGaps, Segment,
};
use crate::utils::decimal::{round_away_from_zero, round_half_away, round_toward_zero, snap15};

/// Return the next value of the generator behind RAND and RANDBETWEEN.
///
/// SplitMix64 over a process-wide counter mixed with the wall clock. The
/// counter keeps consecutive calls apart where the clock is coarse, such as
/// the millisecond clock of a browser. Not for cryptographic use.
fn next_random_u64() -> u64 {
    use std::sync::atomic::{AtomicU64, Ordering};

    const GAMMA: u64 = 0x9E37_79B9_7F4A_7C15;
    static COUNTER: AtomicU64 = AtomicU64::new(0);

    let now = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .unwrap_or_default()
        .as_nanos() as u64;
    let mut z = COUNTER
        .fetch_add(GAMMA, Ordering::Relaxed)
        .wrapping_add(GAMMA)
        ^ now;
    z = (z ^ (z >> 30)).wrapping_mul(0xBF58_476D_1CE4_E5B9);
    z = (z ^ (z >> 27)).wrapping_mul(0x94D0_49BB_1331_11EB);
    z ^ (z >> 31)
}

/// Rounding direction shared by ROUND, ROUNDUP, and ROUNDDOWN.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum RoundMode {
    /// Nearest, with halves rounded away from zero (ROUND).
    Nearest,
    /// Away from zero (ROUNDUP).
    Up,
    /// Toward zero (ROUNDDOWN).
    Down,
}

/// Digit counts are clamped to this magnitude; beyond it no `f64` changes.
const MAX_ROUND_DIGITS: i32 = 400;
/// Largest argument whose factorial is a finite `f64`.
const MAX_FACTORIAL: f64 = 170.0;

/// Round the 15-digit decimal value of `n` to `digits` decimal places
/// (negative digits round to the left of the decimal point), truncating
/// `digits` toward zero.
///
/// Digit counts beyond what an `f64` can resolve leave the value unchanged
/// (positive digits) or collapse it to zero (negative digits). A non-finite
/// input, non-finite digit count, or non-finite result yields `#NUM!`; the
/// function never returns NaN or infinity.
pub(crate) fn round_to_digits(n: f64, digits: f64, mode: RoundMode) -> CellValue {
    let num_error = || CellValue::Error("#NUM!".to_string());
    if !n.is_finite() {
        return num_error();
    }
    let bound = f64::from(MAX_ROUND_DIGITS);
    let Some(digits) = checked_trunc_i32_in(
        digits.clamp(-bound, bound),
        -MAX_ROUND_DIGITS,
        MAX_ROUND_DIGITS,
    ) else {
        return num_error();
    };
    let result = match mode {
        RoundMode::Nearest => round_half_away(n, digits),
        RoundMode::Up => round_away_from_zero(n, digits),
        RoundMode::Down => round_toward_zero(n, digits),
    };
    if result.is_finite() {
        CellValue::Number(result)
    } else {
        num_error()
    }
}

/// Quotient of `n` and `significance`, snapped to 15 significant digits so
/// that a multiple stored with binary noise still divides evenly.
fn multiple_count(n: f64, significance: f64) -> f64 {
    let quotient = n / significance;
    if quotient.abs() < 1e15 {
        snap15(quotient)
    } else {
        quotient
    }
}

/// `count * significance`. The product of an integer and a decimal
/// significance is a decimal too, so its binary noise is removed; a
/// significance such as 1/3 keeps the full `f64` product.
fn multiple_of(count: f64, significance: f64) -> f64 {
    let product = count * significance;
    if product.abs() < 1e15 && snap15(significance) == significance {
        snap15(product)
    } else {
        product
    }
}

/// SUMIF(range, criteria, \[sum_range\])
///
/// `sum_range` gives only its top-left cell and takes the shape of `range`.
/// The first error among the summed cells is the result, here and in SUMIFS.
pub fn fn_sumif(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("SUMIF", args, 2, 3)?;
    let resolved = ctx.resolve_index(&args[0])?;
    let criteria_range = resolved.as_deref().unwrap_or(&args[0]);
    let range = range_arg(criteria_range, ctx)?;
    let criteria_val = ctx.eval_expr(&args[1])?;
    let criteria = prepare_criteria(criteria_val, ctx)?;
    let sum_range = if args.len() == 3 {
        let resized = value_range(&args[2], criteria_range, ctx)?;
        Some(range_arg(resized.as_deref().unwrap_or(&args[2]), ctx)?)
    } else {
        None
    };
    let sum = sum_range.as_ref().unwrap_or(&range);
    let mut gaps = EmptyGaps::new();
    gaps.push(range.len(), &criteria);
    let mut total = 0.0;
    let mut segments = aligned_segments(&[&range, sum], range.len());
    while let Some(segment) = segments.next() {
        match segment {
            Segment::Point(i) => {
                if matches_prepared_criteria(segments.value(0, i), &criteria, ctx)? {
                    let value = segments.value(1, i);
                    if let Some(n) = reference_number(value) {
                        total += n;
                    } else if let Some(error) = error_value(value) {
                        return Ok(error);
                    }
                }
            }
            // The sum value of an empty position is never a number.
            Segment::Gap { start, len } => {
                gaps.matches(ctx, start, len)?;
            }
        }
    }
    Ok(CellValue::Number(total))
}

/// SUMIFS(sum_range, criteria_range1, criteria1, ...)
pub fn fn_sumifs(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("SUMIFS", args, 3, 255)?;
    if !(args.len() - 1).is_multiple_of(2) {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    }
    let (sum, shape) = range_of_shape(&args[0], None, ctx)?;
    let pair_count = (args.len() - 1) / 2;
    let mut criteria_ranges = Vec::with_capacity(pair_count);
    let mut criteria_values = Vec::with_capacity(pair_count);
    for i in 0..pair_count {
        let (range, _) = range_of_shape(&args[1 + i * 2], Some(shape), ctx)?;
        let crit_val = ctx.eval_expr(&args[2 + i * 2])?;
        criteria_ranges.push(range);
        criteria_values.push(prepare_criteria(crit_val, ctx)?);
    }
    let mut gaps = EmptyGaps::new();
    for (range, criteria) in criteria_ranges.iter().zip(criteria_values.iter()) {
        gaps.push(range.len(), criteria);
    }
    let views: Vec<_> = std::iter::once(&sum)
        .chain(criteria_ranges.iter())
        .collect();
    let mut total = 0.0;
    let mut segments = aligned_segments(&views, sum.len());
    while let Some(segment) = segments.next() {
        match segment {
            Segment::Point(idx) => {
                if segments.criteria_match(1, &criteria_ranges, &criteria_values, idx, ctx)? {
                    let value = segments.value(0, idx);
                    if let Some(n) = reference_number(value) {
                        total += n;
                    } else if let Some(error) = error_value(value) {
                        return Ok(error);
                    }
                }
            }
            Segment::Gap { start, len } => {
                gaps.matches(ctx, start, len)?;
            }
        }
    }
    Ok(CellValue::Number(total))
}

/// ROUNDUP(number, digits) - round away from zero
pub fn fn_roundup(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ROUNDUP", args, 2, 2)?;
    let n = ctx.eval_number(&args[0])?;
    let digits = ctx.eval_number(&args[1])?;
    Ok(round_to_digits(n, digits, RoundMode::Up))
}

/// ROUNDDOWN(number, digits) - round toward zero (truncate)
pub fn fn_rounddown(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ROUNDDOWN", args, 2, 2)?;
    let n = ctx.eval_number(&args[0])?;
    let digits = ctx.eval_number(&args[1])?;
    Ok(round_to_digits(n, digits, RoundMode::Down))
}

/// CEILING(number, significance) - round up to nearest multiple of significance
pub fn fn_ceiling(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("CEILING", args, 2, 2)?;
    let n = ctx.eval_number(&args[0])?;
    let sig = ctx.eval_number(&args[1])?;
    if sig == 0.0 {
        return Ok(CellValue::Number(0.0));
    }
    if n > 0.0 && sig < 0.0 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let count = multiple_count(n, sig).ceil();
    Ok(CellValue::Number(multiple_of(count, sig)))
}

/// FLOOR(number, significance) - round down to nearest multiple of significance;
/// a significance of 0 gives 0 for 0 and #DIV/0! for any other number
pub fn fn_floor(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("FLOOR", args, 2, 2)?;
    let n = ctx.eval_number(&args[0])?;
    let sig = ctx.eval_number(&args[1])?;
    if sig == 0.0 {
        return Ok(if n == 0.0 {
            CellValue::Number(0.0)
        } else {
            CellValue::Error("#DIV/0!".to_string())
        });
    }
    if n > 0.0 && sig < 0.0 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let count = multiple_count(n, sig).floor();
    Ok(CellValue::Number(multiple_of(count, sig)))
}

/// SIGN(number) - returns -1, 0, or 1
pub fn fn_sign(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("SIGN", args, 1, 1)?;
    let n = ctx.eval_number(&args[0])?;
    let result = if n > 0.0 {
        1.0
    } else if n < 0.0 {
        -1.0
    } else {
        0.0
    };
    Ok(CellValue::Number(result))
}

/// RAND() - random number between 0 (inclusive) and 1 (exclusive)
pub fn fn_rand(args: &[Expr], _ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("RAND", args, 0, 0)?;
    // The top 53 bits fill an f64 mantissa, so the result stays below 1.
    let r = (next_random_u64() >> 11) as f64 / (1u64 << 53) as f64;
    Ok(CellValue::Number(r))
}

/// RANDBETWEEN(bottom, top) - random integer in [bottom, top]
pub fn fn_randbetween(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("RANDBETWEEN", args, 2, 2)?;
    let bottom = ctx.eval_number(&args[0])?.ceil();
    let top = ctx.eval_number(&args[1])?.floor();
    let (Some(bottom), Some(top)) = (
        checked_trunc_i64(bottom, i64::MIN, i64::MAX),
        checked_trunc_i64(top, i64::MIN, i64::MAX),
    ) else {
        return Ok(CellValue::Error("#NUM!".to_string()));
    };
    if bottom > top {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let Some(range) = top
        .checked_sub(bottom)
        .and_then(|width| width.checked_add(1))
    else {
        return Ok(CellValue::Error("#NUM!".to_string()));
    };
    // `range` is positive, so the offset fits `i64` and stays below it.
    let offset = (next_random_u64() % range as u64) as i64;
    let result = bottom + offset;
    Ok(CellValue::Number(result as f64))
}

/// PI() - returns the value of pi
pub fn fn_pi(args: &[Expr], _ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("PI", args, 0, 0)?;
    Ok(CellValue::Number(std::f64::consts::PI))
}

/// LOG(number, \[base\]) - logarithm with optional base (default 10). Base 1
/// divides by zero, the logarithm of 1.
pub fn fn_log(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("LOG", args, 1, 2)?;
    let n = ctx.eval_number(&args[0])?;
    if n <= 0.0 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let base = if args.len() > 1 {
        ctx.eval_number(&args[1])?
    } else {
        10.0
    };
    if base <= 0.0 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    if base == 1.0 {
        return Ok(CellValue::Error("#DIV/0!".to_string()));
    }
    let result = if base == 10.0 {
        n.log10()
    } else if base == 2.0 {
        n.log2()
    } else {
        // A quotient of two rounded logarithms misses exact powers slightly.
        let quotient = n.ln() / base.ln();
        let nearest = quotient.round();
        if (quotient - nearest).abs() <= 1e-12 * nearest.abs() {
            nearest
        } else {
            quotient
        }
    };
    Ok(CellValue::Number(result))
}

/// LOG10(number) - base-10 logarithm
pub fn fn_log10(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("LOG10", args, 1, 1)?;
    let n = ctx.eval_number(&args[0])?;
    if n <= 0.0 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    Ok(CellValue::Number(n.log10()))
}

/// LN(number) - natural logarithm
pub fn fn_ln(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("LN", args, 1, 1)?;
    let n = ctx.eval_number(&args[0])?;
    if n <= 0.0 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    Ok(CellValue::Number(n.ln()))
}

/// EXP(number) - e raised to the power of number
pub fn fn_exp(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("EXP", args, 1, 1)?;
    let n = ctx.eval_number(&args[0])?;
    Ok(CellValue::Number(n.exp()))
}

/// PRODUCT(args...) - product of all numbers
pub fn fn_product(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("PRODUCT", args, 1, 255)?;
    let nums = ctx.collect_numbers(args)?;
    if nums.is_empty() {
        return Ok(CellValue::Number(0.0));
    }
    let result: f64 = nums.iter().product();
    Ok(CellValue::Number(result))
}

/// SUMPRODUCT(array1, \[array2\], ...) - sum of the products of the elements
/// at the same place.
///
/// Text, logical values and blanks count as 0, but an argument that is a single
/// blank is #VALUE!, as are arguments of different shapes. The first error in
/// the arguments is the result, whatever their shapes.
pub fn fn_sumproduct(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("SUMPRODUCT", args, 1, 255)?;
    let mut views = Vec::new();
    for arg in args {
        let resolved = ctx.resolve_index(arg)?;
        let view = match resolved.as_deref().unwrap_or(arg) {
            Expr::Range { start, end } => ctx.read_range(start, end)?,
            Expr::Array(array) => ctx.read_factors(array)?,
            arg => RangeView::single(ctx.eval_expr(arg)?),
        };
        if view.len() == 1 && view.non_empty_count() == 0 {
            return Ok(CellValue::Error("#VALUE!".to_string()));
        }
        if let Some(error) = view.distinct_values().find_map(error_value) {
            return Ok(error);
        }
        views.push(view);
    }
    let shape = |view: &RangeView| (view.area().width(), view.area().height());
    let Some((first, others)) = views.split_first() else {
        return Ok(CellValue::Number(0.0));
    };
    if others.iter().any(|view| shape(view) != shape(first)) {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    }
    let mut others: Vec<_> = others
        .iter()
        .map(|view| view.non_empty().peekable())
        .collect();
    let mut total = 0.0;
    for (offset, value) in first.non_empty() {
        let mut product = reference_number(value).unwrap_or(0.0);
        for values in &mut others {
            while values.next_if(|(at, _)| *at < offset).is_some() {}
            let factor = values
                .next_if(|(at, _)| *at == offset)
                .and_then(|(_, value)| reference_number(value));
            product *= factor.unwrap_or(0.0);
        }
        total += product;
    }
    Ok(CellValue::Number(total))
}

/// QUOTIENT(numerator, denominator) - integer part of a division
pub fn fn_quotient(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("QUOTIENT", args, 2, 2)?;
    let num = ctx.eval_number(&args[0])?;
    let den = ctx.eval_number(&args[1])?;
    if den == 0.0 {
        return Ok(CellValue::Error("#DIV/0!".to_string()));
    }
    let result = (num / den).trunc();
    Ok(CellValue::Number(result))
}

/// FACT(number) - factorial of a non-negative integer
pub fn fn_fact(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("FACT", args, 1, 1)?;
    let n = ctx.eval_number(&args[0])?;
    let truncated = n.floor();
    if !(0.0..=MAX_FACTORIAL).contains(&truncated) {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let n_int = truncated as u64;
    ctx.charge_evaluation_work(n_int.saturating_sub(1))?;
    let result: f64 = (2..=n_int).map(|factor| factor as f64).product();
    Ok(CellValue::Number(result))
}

#[cfg(test)]
mod tests {
    use crate::cell::CellValue;
    use crate::formula::eval::{evaluate, CellSnapshot};
    use crate::formula::parser::parse_formula;

    fn eval_with_data(formula: &str, data: &[(&str, u32, u32, CellValue)]) -> CellValue {
        let mut snap = CellSnapshot::new("Sheet1".to_string());
        for (sheet, col, row, val) in data {
            snap.set_cell(sheet, *col, *row, val.clone());
        }
        let expr = parse_formula(formula).unwrap();
        evaluate(&expr, &snap).unwrap()
    }

    fn eval(formula: &str) -> CellValue {
        eval_with_data(formula, &[])
    }

    fn approx_eq(a: f64, b: f64) -> bool {
        (a - b).abs() < 1e-9
    }

    // SUMIF tests

    #[test]
    fn sumif_greater_than() {
        let data = vec![
            ("Sheet1", 1, 1, CellValue::Number(1.0)),
            ("Sheet1", 1, 2, CellValue::Number(5.0)),
            ("Sheet1", 1, 3, CellValue::Number(10.0)),
        ];
        let result = eval_with_data("SUMIF(A1:A3,\">3\")", &data);
        assert_eq!(result, CellValue::Number(15.0));
    }

    #[test]
    fn sumif_less_than_or_equal() {
        let data = vec![
            ("Sheet1", 1, 1, CellValue::Number(1.0)),
            ("Sheet1", 1, 2, CellValue::Number(5.0)),
            ("Sheet1", 1, 3, CellValue::Number(10.0)),
        ];
        let result = eval_with_data("SUMIF(A1:A3,\"<=5\")", &data);
        assert_eq!(result, CellValue::Number(6.0));
    }

    #[test]
    fn sumif_exact_text_match() {
        let data = vec![
            ("Sheet1", 1, 1, CellValue::String("Apple".to_string())),
            ("Sheet1", 2, 1, CellValue::Number(10.0)),
            ("Sheet1", 1, 2, CellValue::String("Banana".to_string())),
            ("Sheet1", 2, 2, CellValue::Number(20.0)),
            ("Sheet1", 1, 3, CellValue::String("Apple".to_string())),
            ("Sheet1", 2, 3, CellValue::Number(30.0)),
        ];
        let result = eval_with_data("SUMIF(A1:A3,\"Apple\",B1:B3)", &data);
        assert_eq!(result, CellValue::Number(40.0));
    }

    #[test]
    fn sumif_not_equal() {
        let data = vec![
            ("Sheet1", 1, 1, CellValue::Number(0.0)),
            ("Sheet1", 1, 2, CellValue::Number(5.0)),
            ("Sheet1", 1, 3, CellValue::Number(0.0)),
        ];
        let result = eval_with_data("SUMIF(A1:A3,\"<>0\")", &data);
        assert_eq!(result, CellValue::Number(5.0));
    }

    #[test]
    fn sumif_no_sum_range() {
        let data = vec![
            ("Sheet1", 1, 1, CellValue::Number(2.0)),
            ("Sheet1", 1, 2, CellValue::Number(4.0)),
            ("Sheet1", 1, 3, CellValue::Number(6.0)),
        ];
        let result = eval_with_data("SUMIF(A1:A3,\">3\")", &data);
        assert_eq!(result, CellValue::Number(10.0));
    }

    // SUMIFS tests

    #[test]
    fn sumifs_multi_criteria() {
        let data = vec![
            ("Sheet1", 1, 1, CellValue::String("A".to_string())),
            ("Sheet1", 2, 1, CellValue::Number(1.0)),
            ("Sheet1", 3, 1, CellValue::Number(10.0)),
            ("Sheet1", 1, 2, CellValue::String("B".to_string())),
            ("Sheet1", 2, 2, CellValue::Number(2.0)),
            ("Sheet1", 3, 2, CellValue::Number(20.0)),
            ("Sheet1", 1, 3, CellValue::String("A".to_string())),
            ("Sheet1", 2, 3, CellValue::Number(3.0)),
            ("Sheet1", 3, 3, CellValue::Number(30.0)),
        ];
        let result = eval_with_data("SUMIFS(C1:C3,A1:A3,\"A\",B1:B3,\">1\")", &data);
        assert_eq!(result, CellValue::Number(30.0));
    }

    // ROUNDUP tests

    #[test]
    fn roundup_positive() {
        let result = eval("ROUNDUP(3.2,0)");
        assert_eq!(result, CellValue::Number(4.0));
    }

    #[test]
    fn roundup_negative() {
        let result = eval("ROUNDUP(-3.2,0)");
        assert_eq!(result, CellValue::Number(-4.0));
    }

    #[test]
    fn roundup_with_digits() {
        let result = eval("ROUNDUP(3.14159,2)");
        assert_eq!(result, CellValue::Number(3.15));
    }

    // ROUNDDOWN tests

    #[test]
    fn rounddown_positive() {
        let result = eval("ROUNDDOWN(3.9,0)");
        assert_eq!(result, CellValue::Number(3.0));
    }

    #[test]
    fn rounddown_negative() {
        let result = eval("ROUNDDOWN(-3.9,0)");
        assert_eq!(result, CellValue::Number(-3.0));
    }

    // CEILING tests

    #[test]
    fn ceiling_basic() {
        let result = eval("CEILING(2.5,1)");
        assert_eq!(result, CellValue::Number(3.0));
    }

    #[test]
    fn ceiling_significance() {
        let result = eval("CEILING(4.42,0.05)");
        if let CellValue::Number(n) = result {
            assert!(approx_eq(n, 4.45));
        } else {
            panic!("expected number");
        }
    }

    // FLOOR tests

    #[test]
    fn floor_basic() {
        let result = eval("FLOOR(2.5,1)");
        assert_eq!(result, CellValue::Number(2.0));
    }

    #[test]
    fn floor_zero_significance() {
        let result = eval("FLOOR(2.5,0)");
        assert_eq!(result, CellValue::Error("#DIV/0!".to_string()));
    }

    // SIGN tests

    #[test]
    fn sign_positive() {
        assert_eq!(eval("SIGN(42)"), CellValue::Number(1.0));
    }

    #[test]
    fn sign_negative() {
        assert_eq!(eval("SIGN(-42)"), CellValue::Number(-1.0));
    }

    #[test]
    fn sign_zero() {
        assert_eq!(eval("SIGN(0)"), CellValue::Number(0.0));
    }

    // PI test

    #[test]
    fn pi_value() {
        if let CellValue::Number(n) = eval("PI()") {
            assert!(approx_eq(n, std::f64::consts::PI));
        } else {
            panic!("expected number");
        }
    }

    // LOG tests

    #[test]
    fn log_base10_default() {
        if let CellValue::Number(n) = eval("LOG(100)") {
            assert!(approx_eq(n, 2.0));
        } else {
            panic!("expected number");
        }
    }

    #[test]
    fn log_base2() {
        if let CellValue::Number(n) = eval("LOG(8,2)") {
            assert!(approx_eq(n, 3.0));
        } else {
            panic!("expected number");
        }
    }

    #[test]
    fn log_negative_input() {
        assert_eq!(eval("LOG(-1)"), CellValue::Error("#NUM!".to_string()));
    }

    // LOG10 test

    #[test]
    fn log10_basic() {
        if let CellValue::Number(n) = eval("LOG10(1000)") {
            assert!(approx_eq(n, 3.0));
        } else {
            panic!("expected number");
        }
    }

    // LN test

    #[test]
    fn ln_basic() {
        if let CellValue::Number(n) = eval("LN(1)") {
            assert!(approx_eq(n, 0.0));
        } else {
            panic!("expected number");
        }
    }

    // EXP test

    #[test]
    fn exp_basic() {
        if let CellValue::Number(n) = eval("EXP(0)") {
            assert!(approx_eq(n, 1.0));
        } else {
            panic!("expected number");
        }
    }

    #[test]
    fn exp_one() {
        if let CellValue::Number(n) = eval("EXP(1)") {
            assert!(approx_eq(n, std::f64::consts::E));
        } else {
            panic!("expected number");
        }
    }

    // PRODUCT test

    #[test]
    fn product_basic() {
        assert_eq!(eval("PRODUCT(2,3,4)"), CellValue::Number(24.0));
    }

    // QUOTIENT test

    #[test]
    fn quotient_basic() {
        assert_eq!(eval("QUOTIENT(7,2)"), CellValue::Number(3.0));
    }

    #[test]
    fn quotient_negative() {
        assert_eq!(eval("QUOTIENT(-7,2)"), CellValue::Number(-3.0));
    }

    #[test]
    fn quotient_div_zero() {
        assert_eq!(
            eval("QUOTIENT(7,0)"),
            CellValue::Error("#DIV/0!".to_string())
        );
    }

    // FACT test

    #[test]
    fn fact_basic() {
        assert_eq!(eval("FACT(5)"), CellValue::Number(120.0));
    }

    #[test]
    fn fact_zero() {
        assert_eq!(eval("FACT(0)"), CellValue::Number(1.0));
    }

    #[test]
    fn fact_negative() {
        assert_eq!(eval("FACT(-1)"), CellValue::Error("#NUM!".to_string()));
    }

    // RAND test (just verify it returns a number in [0, 1))

    #[test]
    fn rand_returns_number() {
        if let CellValue::Number(n) = eval("RAND()") {
            assert!((0.0..1.0).contains(&n));
        } else {
            panic!("expected number");
        }
    }

    // RANDBETWEEN test

    #[test]
    fn randbetween_returns_integer_in_range() {
        if let CellValue::Number(n) = eval("RANDBETWEEN(1,10)") {
            assert!((1.0..=10.0).contains(&n));
            assert_eq!(n, n.floor());
        } else {
            panic!("expected number");
        }
    }

    #[test]
    fn randbetween_invalid_range() {
        assert_eq!(
            eval("RANDBETWEEN(10,1)"),
            CellValue::Error("#NUM!".to_string())
        );
    }

    #[test]
    fn randbetween_rejects_ranges_that_overflow_i64() {
        assert_eq!(
            eval("RANDBETWEEN(-9223372036854775808,9223372036854775807)"),
            CellValue::Error("#NUM!".to_string())
        );
    }
}
