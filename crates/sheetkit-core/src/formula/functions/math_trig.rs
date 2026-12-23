//! Trigonometric, rounding, and number functions: ACOS, BASE, GCD, ROMAN, TRUNC, and others.

use std::f64::consts::{FRAC_PI_2, PI};

use crate::cell::CellValue;
use crate::error::{Error, Result};
use crate::formula::ast::Expr;
use crate::formula::eval::{
    coerce_to_string, finite_number, range_allocation_error, ErrorArguments, Evaluator,
};
use crate::formula::functions::conversion::checked_trunc_i64;
use crate::formula::functions::math::{round_to_digits, RoundMode};
use crate::formula::functions::table::{gives_array, repeats, takes, Builtin, Parameter, Unions};
use crate::formula::functions::{
    check_arg_count, check_text_bytes, finished_text, is_text, range_arg, total,
};
use crate::formula::value::{Mode, Value};
use crate::utils::decimal::snap15;

/// The function `name` of this family, given in uppercase and without a
/// prefix.
pub(super) fn lookup(name: &str) -> Option<Builtin> {
    use Parameter::{Cells, NoReference, Value};
    const TOOLPAK_UNIONS: Unions = Unions::Error("#VALUE!");
    Some(match name {
        "ACOS" => takes(fn_acos, &[Value]),
        "ACOSH" => takes(fn_acosh, &[Value]),
        "ACOT" => takes(fn_acot, &[Value]),
        "ACOTH" => takes(fn_acoth, &[Value]),
        "ARABIC" => takes(fn_arabic, &[Value]),
        "ASIN" => takes(fn_asin, &[Value]),
        "ASINH" => takes(fn_asinh, &[Value]),
        "ATAN" => takes(fn_atan, &[Value]),
        "ATAN2" => takes(fn_atan2, &[Value, Value]),
        "ATANH" => takes(fn_atanh, &[Value]),
        "BASE" => takes(fn_base, &[Value, Value, Value]),
        "CEILING.MATH" => takes(fn_ceiling_math, &[Value, Value, Value]),
        "CEILING.PRECISE" => takes(fn_ceiling_precise, &[Value, Value]),
        "COMBIN" => takes(fn_combin, &[Value, Value]),
        "COMBINA" => takes(fn_combina, &[Value, Value]),
        "COS" => takes(fn_cos, &[Value]),
        "COSH" => takes(fn_cosh, &[Value]),
        "COT" => takes(fn_cot, &[Value]),
        "COTH" => takes(fn_coth, &[Value]),
        "CSC" => takes(fn_csc, &[Value]),
        "CSCH" => takes(fn_csch, &[Value]),
        "DECIMAL" => takes(fn_decimal, &[Value, Value]),
        "DEGREES" => takes(fn_degrees, &[Value]),
        "EVEN" => takes(fn_even, &[Value]),
        "FACTDOUBLE" => takes(fn_factdouble, &[NoReference]),
        "FLOOR.MATH" => takes(fn_floor_math, &[Value, Value, Value]),
        "FLOOR.PRECISE" => takes(fn_floor_precise, &[Value, Value]),
        "GCD" => repeats(fn_gcd, &[], &[Cells]).unions(TOOLPAK_UNIONS),
        "ISO.CEILING" => takes(fn_iso_ceiling, &[Value, Value]),
        "LCM" => repeats(fn_lcm, &[], &[Cells]).unions(TOOLPAK_UNIONS),
        "MROUND" => takes(fn_mround, &[NoReference, NoReference]),
        "MULTINOMIAL" => repeats(fn_multinomial, &[], &[Cells]).unions(TOOLPAK_UNIONS),
        "ODD" => takes(fn_odd, &[Value]),
        "PERCENTOF" => gives_array(percentof, &[Cells, Cells], &[]).errors(ErrorArguments::Receive),
        "RADIANS" => takes(fn_radians, &[Value]),
        "ROMAN" => takes(fn_roman, &[Value, Value]),
        "SEC" => takes(fn_sec, &[Value]),
        "SECH" => takes(fn_sech, &[Value]),
        "SERIESSUM" => takes(
            fn_seriessum,
            &[NoReference, NoReference, NoReference, Cells],
        )
        .unions(TOOLPAK_UNIONS),
        "SIN" => takes(fn_sin, &[Value]),
        "SINH" => takes(fn_sinh, &[Value]),
        "SQRTPI" => takes(fn_sqrtpi, &[NoReference]),
        "SUMSQ" => repeats(fn_sumsq, &[], &[Cells]),
        "TAN" => takes(fn_tan, &[Value]),
        "TANH" => takes(fn_tanh, &[Value]),
        "TRUNC" => takes(fn_trunc, &[Value, Value]),
        _ => return None,
    })
}

/// Angles from here on are #NUM! in the trigonometric functions.
const ANGLE_LIMIT: f64 = 134_217_728.0;
/// Largest integer that GCD and LCM take and give, 2^53.
const MAX_INTEGER: f64 = 9_007_199_254_740_992.0;
/// Largest number of items that COMBIN and COMBINA choose from.
const MAX_ITEMS: f64 = 2_147_483_646.0;
/// Steps after which a number of combinations has passed every finite `f64`.
const MAX_COMBINATION_STEPS: f64 = 1_024.0;
/// Largest argument whose double factorial is a finite `f64`.
const MAX_DOUBLE_FACTORIAL: f64 = 300.0;
/// Largest sum of arguments that MULTINOMIAL takes: 171! is no finite `f64`.
const MAX_MULTINOMIAL_SUM: f64 = 170.0;
/// Longest text that ARABIC and DECIMAL read, and longest padding of BASE.
const MAX_TEXT_LEN: usize = 255;
/// Largest exponent of a number below 0 in SERIESSUM, 2^32 - 1.
const MAX_NEGATIVE_BASE_EXPONENT: f64 = 4_294_967_295.0;

/// The cell error `code` as an error of the evaluation.
fn formula_error(code: &str) -> Error {
    Error::FormulaError(code.to_string())
}

/// The cell error `code` as a result.
fn error_result(code: &str) -> Result<CellValue> {
    Ok(CellValue::Error(code.to_string()))
}

/// Applies `compute` to the only argument of `name`. NaN and infinities are
/// #NUM!.
fn of_number(
    name: &str,
    args: &[Expr],
    ctx: &mut Evaluator,
    compute: fn(f64) -> f64,
) -> Result<CellValue> {
    check_arg_count(name, args, 1, 1)?;
    Ok(finite_number(compute(ctx.eval_number(&args[0])?)))
}

/// Gives 1 divided by `compute` of the only argument of `name`: #DIV/0! for
/// a divisor of 0, and 0 for a quotient below the smallest normal number.
fn reciprocal_of(
    name: &str,
    args: &[Expr],
    ctx: &mut Evaluator,
    compute: fn(f64) -> f64,
) -> Result<CellValue> {
    check_arg_count(name, args, 1, 1)?;
    let divisor = compute(ctx.eval_number(&args[0])?);
    if divisor == 0.0 || divisor.is_subnormal() {
        return error_result("#DIV/0!");
    }
    let quotient = 1.0 / divisor;
    Ok(finite_number(if quotient.is_subnormal() {
        0.0
    } else {
        quotient
    }))
}

/// `angle` when Excel calculates its trigonometric functions, or NaN.
fn limited(angle: f64) -> f64 {
    if angle.abs() < ANGLE_LIMIT {
        angle
    } else {
        f64::NAN
    }
}

/// SIN(number) - sine of an angle in radians
fn fn_sin(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_number("SIN", args, ctx, |x| limited(x).sin())
}

/// COS(number) - cosine of an angle in radians
fn fn_cos(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_number("COS", args, ctx, |x| limited(x).cos())
}

/// TAN(number) - tangent of an angle in radians
fn fn_tan(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_number("TAN", args, ctx, |x| limited(x).tan())
}

/// CSC(number) - cosecant of an angle in radians
fn fn_csc(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    reciprocal_of("CSC", args, ctx, |x| limited(x).sin())
}

/// SEC(number) - secant of an angle in radians
fn fn_sec(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    reciprocal_of("SEC", args, ctx, |x| limited(x).cos())
}

/// COT(number) - cotangent of an angle in radians
fn fn_cot(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    reciprocal_of("COT", args, ctx, |x| limited(x).tan())
}

/// SINH(number) - hyperbolic sine; #NUM! where e^|number| overflows
fn fn_sinh(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_number("SINH", args, ctx, |x| {
        if x.abs().exp().is_finite() {
            x.sinh()
        } else {
            f64::NAN
        }
    })
}

/// COSH(number) - hyperbolic cosine; #NUM! where e^|number| overflows
fn fn_cosh(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_number("COSH", args, ctx, |x| {
        if x.abs().exp().is_finite() {
            x.cosh()
        } else {
            f64::NAN
        }
    })
}

/// TANH(number) - hyperbolic tangent
fn fn_tanh(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_number("TANH", args, ctx, f64::tanh)
}

/// CSCH(number) - hyperbolic cosecant
fn fn_csch(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    reciprocal_of("CSCH", args, ctx, f64::sinh)
}

/// SECH(number) - hyperbolic secant
fn fn_sech(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    reciprocal_of("SECH", args, ctx, f64::cosh)
}

/// COTH(number) - hyperbolic cotangent
fn fn_coth(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    reciprocal_of("COTH", args, ctx, f64::tanh)
}

/// The arc sine as Excel rounds it: below -0.5 the argument has only the
/// digits that `1 - x` keeps.
fn arc_sine(x: f64) -> f64 {
    if (-1.0..-0.5).contains(&x) {
        (1.0 - (1.0 - x)).asin()
    } else {
        x.asin()
    }
}

/// ACOS(number) - arc cosine in radians, like Excel's the complement of the
/// arc sine, which has fewer digits near 1
fn fn_acos(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_number("ACOS", args, ctx, |x| FRAC_PI_2 - arc_sine(x))
}

/// ASIN(number) - arc sine in radians
fn fn_asin(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_number("ASIN", args, ctx, arc_sine)
}

/// ATAN(number) - arc tangent in radians
fn fn_atan(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_number("ATAN", args, ctx, f64::atan)
}

/// ACOT(number) - arc cotangent in radians, between 0 and pi
fn fn_acot(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_number("ACOT", args, ctx, |x| 1.0_f64.atan2(x))
}

/// ATAN2(x_num, y_num) - angle of the point (x, y) in radians; #NUM! when
/// y / x overflows
fn fn_atan2(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ATAN2", args, 2, 2)?;
    let x = ctx.eval_number(&args[0])?;
    let y = ctx.eval_number(&args[1])?;
    if x == 0.0 && y == 0.0 {
        return error_result("#DIV/0!");
    }
    if x != 0.0 && (y / x).is_infinite() {
        return error_result("#NUM!");
    }
    Ok(finite_number(y.atan2(x)))
}

/// ASINH(number) - inverse hyperbolic sine, by its definition: like Excel's,
/// it loses digits near 0 and is #NUM! where the square overflows
fn fn_asinh(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_number("ASINH", args, ctx, |x| {
        let magnitude = x.abs();
        let result = (magnitude + (magnitude * magnitude + 1.0).sqrt()).ln();
        result.copysign(x)
    })
}

/// ACOSH(number) - inverse hyperbolic cosine; #NUM! where the square overflows
fn fn_acosh(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_number("ACOSH", args, ctx, |x| (x + (x * x - 1.0).sqrt()).ln())
}

/// ATANH(number) - inverse hyperbolic tangent
fn fn_atanh(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_number("ATANH", args, ctx, |x| x.abs().atanh().copysign(x))
}

/// ACOTH(number) - inverse hyperbolic cotangent
fn fn_acoth(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_number("ACOTH", args, ctx, |x| {
        let magnitude = x.abs();
        if magnitude <= 1.0 {
            return f64::NAN;
        }
        (0.5 * (2.0 / (magnitude - 1.0)).ln_1p()).copysign(x)
    })
}

/// DEGREES(angle) - radians converted to degrees
fn fn_degrees(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_number("DEGREES", args, ctx, f64::to_degrees)
}

/// RADIANS(angle) - degrees converted to radians
fn fn_radians(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_number("RADIANS", args, ctx, f64::to_radians)
}

/// EVEN(number) - number rounded away from zero to an even integer
fn fn_even(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_number("EVEN", args, ctx, |x| {
        2.0 * (x.abs() / 2.0).ceil() * sign(x)
    })
}

/// ODD(number) - number rounded away from zero to an odd integer, 1 for 0
fn fn_odd(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_number("ODD", args, ctx, |x| {
        let pairs = ((x.abs() - 1.0) / 2.0).ceil().max(0.0);
        (2.0 * pairs + 1.0) * sign(x)
    })
}

/// -1 for a number below 0, or 1.
fn sign(x: f64) -> f64 {
    if x < 0.0 {
        -1.0
    } else {
        1.0
    }
}

/// TRUNC(number, \[num_digits\]) - number cut after some decimal places
fn fn_trunc(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("TRUNC", args, 1, 2)?;
    let number = ctx.eval_number(&args[0])?;
    let digits = match args.get(1) {
        Some(digits) => ctx.eval_number(digits)?,
        None => 0.0,
    };
    Ok(round_to_digits(number, digits, RoundMode::Down))
}

/// The direction in which a number is rounded to a multiple.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Toward {
    Below,
    Above,
}

/// Rounds the first argument to a multiple of the second one, whose sign does
/// not count and which is 1 when omitted. A third argument other than 0 turns
/// the direction for numbers below 0.
fn to_multiple(args: &[Expr], ctx: &mut Evaluator, toward: Toward) -> Result<CellValue> {
    let Some(number) = args.first() else {
        return error_result("#VALUE!");
    };
    let number = ctx.eval_number(number)?;
    let significance = match args.get(1) {
        None | Some(Expr::Missing) => 1.0,
        Some(significance) => ctx.eval_number(significance)?.abs(),
    };
    let turned = match args.get(2) {
        Some(mode) => ctx.eval_number(mode)? != 0.0 && number < 0.0,
        None => false,
    };
    if significance == 0.0 {
        return Ok(CellValue::Number(0.0));
    }
    let quotient = snap15(number / significance);
    let count = if (toward == Toward::Above) == turned {
        quotient.floor()
    } else {
        quotient.ceil()
    };
    Ok(finite_number(count * significance))
}

/// CEILING.MATH(number, \[significance\], \[mode\]) - multiple above, or away
/// from zero with a mode other than 0
fn fn_ceiling_math(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("CEILING.MATH", args, 1, 3)?;
    to_multiple(args, ctx, Toward::Above)
}

/// FLOOR.MATH(number, \[significance\], \[mode\]) - multiple below, or toward
/// zero with a mode other than 0
fn fn_floor_math(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("FLOOR.MATH", args, 1, 3)?;
    to_multiple(args, ctx, Toward::Below)
}

/// CEILING.PRECISE(number, \[significance\]) - multiple above
fn fn_ceiling_precise(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("CEILING.PRECISE", args, 1, 2)?;
    to_multiple(args, ctx, Toward::Above)
}

/// ISO.CEILING(number, \[significance\]) - multiple above
fn fn_iso_ceiling(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ISO.CEILING", args, 1, 2)?;
    to_multiple(args, ctx, Toward::Above)
}

/// FLOOR.PRECISE(number, \[significance\]) - multiple below
fn fn_floor_precise(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("FLOOR.PRECISE", args, 1, 2)?;
    to_multiple(args, ctx, Toward::Below)
}

/// The number that a function of the Analysis ToolPak reads from `value`: no
/// logical value is one.
fn toolpak_number(value: &CellValue, ctx: &Evaluator) -> Result<f64> {
    match value {
        CellValue::Bool(_) => Err(formula_error("#VALUE!")),
        value => ctx.number(value),
    }
}

/// [`toolpak_number`] of the argument `arg`; an omitted one is #N/A.
fn toolpak_argument(arg: &Expr, ctx: &mut Evaluator) -> Result<f64> {
    if matches!(arg, Expr::Missing) {
        return Err(formula_error("#N/A"));
    }
    let value = ctx.eval_expr(arg)?;
    toolpak_number(&value, ctx)
}

/// How far below an integer MROUND still takes a number for that integer.
const MROUND_TOLERANCE: f64 = 5e-15;

/// MROUND(number, multiple) - nearest multiple, halves away from zero; #NUM!
/// for arguments of different signs
fn fn_mround(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("MROUND", args, 2, 2)?;
    let number = toolpak_argument(&args[0], ctx)?;
    let multiple = toolpak_argument(&args[1], ctx)?;
    if number == 0.0 || multiple == 0.0 {
        return Ok(CellValue::Number(0.0));
    }
    if (number < 0.0) != (multiple < 0.0) {
        return error_result("#NUM!");
    }
    let shifted = number / multiple + 0.5;
    let above = shifted.ceil();
    let count = if above - shifted < MROUND_TOLERANCE {
        above
    } else {
        shifted.floor()
    };
    Ok(finite_number(count * multiple))
}

/// SQRTPI(number) - square root of number * pi
fn fn_sqrtpi(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("SQRTPI", args, 1, 1)?;
    let number = toolpak_argument(&args[0], ctx)?;
    Ok(finite_number((number * PI).sqrt()))
}

/// FACTDOUBLE(number) - product of number, number - 2, and so on; 1 for -1
fn fn_factdouble(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("FACTDOUBLE", args, 1, 1)?;
    let number = toolpak_argument(&args[0], ctx)?;
    let first = number.trunc();
    if number < -1.0 || first > MAX_DOUBLE_FACTORIAL {
        return error_result("#NUM!");
    }
    ctx.charge_evaluation_work((first.max(0.0) / 2.0) as u64)?;
    let mut product = 1.0;
    let mut factor = first;
    while factor > 1.0 {
        product *= factor;
        factor -= 2.0;
    }
    Ok(finite_number(product))
}

/// Number of ways to choose `chosen` of `items`, whole numbers with
/// `0 <= chosen <= items`; #NUM! when it is no finite `f64`.
///
/// Each step at least doubles the result, so an overflow ends the loop after
/// [`MAX_COMBINATION_STEPS`].
fn combinations(items: f64, chosen: f64, ctx: &Evaluator) -> Result<CellValue> {
    let chosen = chosen.min(items - chosen);
    let rest = items - chosen;
    ctx.charge_evaluation_work(chosen.min(MAX_COMBINATION_STEPS) as u64)?;
    let mut result = 1.0_f64;
    let mut step = 1.0;
    while step <= chosen && result.is_finite() {
        let product = result * (rest + step);
        result = if product.is_finite() {
            product / step
        } else {
            result / step * (rest + step)
        };
        step += 1.0;
    }
    Ok(finite_number(result))
}

/// COMBIN(number, number_chosen) - combinations without repetition
fn fn_combin(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("COMBIN", args, 2, 2)?;
    let items = ctx.eval_number(&args[0])?;
    let chosen = ctx.eval_number(&args[1])?;
    if items < 0.0 || chosen < 0.0 {
        return error_result("#NUM!");
    }
    let (items, chosen) = (items.trunc(), chosen.trunc());
    if items > MAX_ITEMS || chosen > items {
        return error_result("#NUM!");
    }
    combinations(items, chosen, ctx)
}

/// COMBINA(number, number_chosen) - combinations with repetition
fn fn_combina(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("COMBINA", args, 2, 2)?;
    let items = ctx.eval_number(&args[0])?.trunc();
    let chosen = ctx.eval_number(&args[1])?;
    if items == 0.0 && chosen.trunc() == 0.0 {
        return Ok(CellValue::Number(1.0));
    }
    if chosen < 0.0 {
        return error_result("#NUM!");
    }
    let chosen = chosen.trunc();
    let total = items + chosen - 1.0;
    if items < 1.0 || total > MAX_ITEMS {
        return error_result("#NUM!");
    }
    combinations(total, chosen, ctx)
}

/// The numbers that GCD, LCM, and MULTINOMIAL read, cut to integers.
///
/// A blank cell and an omitted argument do not count, but blank cells among
/// several cells are a 0, and an omitted first argument is #N/A. #VALUE! when
/// nothing counts; #NUM! for a number below 0.
fn whole_numbers(args: &[Expr], ctx: &mut Evaluator) -> Result<Vec<f64>> {
    if matches!(args.first(), Some(Expr::Missing)) {
        return Err(formula_error("#N/A"));
    }
    let mut numbers = Vec::new();
    for arg in args {
        let view = range_arg(arg, ctx)?;
        numbers
            .try_reserve(
                usize::try_from(view.non_empty_count())
                    .unwrap_or(usize::MAX)
                    .max(1),
            )
            .map_err(|_| range_allocation_error())?;
        if view.len() > 1 && view.non_empty_count() < view.len() {
            numbers.push(0.0);
        }
        for (_, value) in view.non_empty() {
            numbers.push(toolpak_number(value, ctx)?);
        }
    }
    if numbers.is_empty() {
        return Err(formula_error("#VALUE!"));
    }
    if numbers.iter().any(|number| *number < 0.0) {
        return Err(formula_error("#NUM!"));
    }
    for number in &mut numbers {
        *number = number.trunc();
    }
    Ok(numbers)
}

/// The numbers of [`whole_numbers`] for GCD and LCM, which take at most 2^53.
fn integers(args: &[Expr], ctx: &mut Evaluator) -> Result<Vec<u64>> {
    let numbers = whole_numbers(args, ctx)?;
    if numbers.iter().any(|number| *number > MAX_INTEGER) {
        return Err(formula_error("#NUM!"));
    }
    Ok(numbers.into_iter().map(|number| number as u64).collect())
}

/// Greatest common divisor; that of a number and 0 is the number.
fn gcd(mut a: u64, mut b: u64) -> u64 {
    while b != 0 {
        (a, b) = (b, a % b);
    }
    a
}

/// GCD(number1, \[number2\], ...) - greatest common divisor
fn fn_gcd(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("GCD", args, 1, 255)?;
    let divisor = integers(args, ctx)?.into_iter().fold(0, gcd);
    Ok(CellValue::Number(divisor as f64))
}

/// LCM(number1, \[number2\], ...) - least common multiple; #NUM! above 2^53
fn fn_lcm(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("LCM", args, 1, 255)?;
    let numbers = integers(args, ctx)?;
    if numbers.contains(&0) {
        return Ok(CellValue::Number(0.0));
    }
    let mut multiple = 1_u64;
    for number in numbers {
        let factor = number / gcd(multiple, number);
        match multiple.checked_mul(factor) {
            Some(product) if product as f64 <= MAX_INTEGER => multiple = product,
            _ => return error_result("#NUM!"),
        }
    }
    Ok(CellValue::Number(multiple as f64))
}

/// MULTINOMIAL(number1, \[number2\], ...) - factorial of the sum divided by the
/// product of the factorials
fn fn_multinomial(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("MULTINOMIAL", args, 1, 255)?;
    let numbers = whole_numbers(args, ctx)?;
    let sum = numbers.iter().sum::<f64>();
    if sum > MAX_MULTINOMIAL_SUM {
        return error_result("#NUM!");
    }
    ctx.charge_evaluation_work(sum as u64)?;
    let mut result = 1.0;
    let mut total = 0.0;
    for number in numbers {
        let mut step = 1.0;
        while step <= number {
            total += 1.0;
            result = result * total / step;
            step += 1.0;
        }
    }
    Ok(finite_number(result))
}

/// The coefficients of SERIESSUM. In an array or among several cells, blanks do
/// not count, and text is #VALUE!, also when it is a number.
fn coefficients(arg: &Expr, ctx: &mut Evaluator) -> Result<Vec<f64>> {
    if matches!(arg, Expr::Missing) {
        return Err(formula_error("#N/A"));
    }
    let view = range_arg(arg, ctx)?;
    let is_list = view.len() > 1 || matches!(arg, Expr::Array(_));
    let mut numbers = Vec::new();
    numbers
        .try_reserve(
            usize::try_from(view.non_empty_count())
                .unwrap_or(usize::MAX)
                .max(1),
        )
        .map_err(|_| range_allocation_error())?;
    if !is_list && view.non_empty_count() == 0 {
        numbers.push(0.0);
    }
    for (_, value) in view.non_empty() {
        if is_list && is_text(value) {
            return Err(formula_error("#VALUE!"));
        }
        numbers.push(toolpak_number(value, ctx)?);
    }
    Ok(numbers)
}

/// SERIESSUM(x, n, m, coefficients) - sum of the coefficients times x^n,
/// x^(n+m), x^(n+2m), and so on. A power that is no real number counts as 0.
fn fn_seriessum(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("SERIESSUM", args, 4, 4)?;
    let x = toolpak_argument(&args[0], ctx)?;
    let first = toolpak_argument(&args[1], ctx)?;
    let step = toolpak_argument(&args[2], ctx)?;
    let coefficients = coefficients(&args[3], ctx)?;
    let mut sum = 0.0;
    for (index, coefficient) in coefficients.into_iter().enumerate() {
        let exponent = first + index as f64 * step;
        if x == 0.0 && exponent <= 0.0 {
            return error_result("#NUM!");
        }
        let power = x.powf(exponent);
        let is_too_high = x < 0.0 && exponent.abs() > MAX_NEGATIVE_BASE_EXPONENT;
        if power.is_infinite() || is_too_high {
            return error_result("#NUM!");
        }
        if !power.is_nan() {
            sum += coefficient * power;
        }
    }
    Ok(finite_number(sum))
}

/// SUMSQ(number1, \[number2\], ...) - sum of the squares
fn fn_sumsq(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("SUMSQ", args, 1, 255)?;
    let squares = ctx.collect_numbers(args)?.into_iter().map(|n| n * n);
    Ok(finite_number(squares.sum()))
}

/// The sum of an argument of PERCENTOF; `None` for an error value in a
/// reference or an array.
fn part_sum(arg: &Expr, ctx: &mut Evaluator) -> Result<Option<f64>> {
    if !matches!(arg, Expr::Range { .. } | Expr::CellRef(_) | Expr::Array(_)) {
        let value = ctx.eval_expr(arg)?;
        return ctx.number(&value).map(Some);
    }
    match ctx.collect_numbers(std::slice::from_ref(arg)) {
        Ok(numbers) => Ok(Some(total(&numbers))),
        Err(Error::FormulaError(_)) => Ok(None),
        Err(error) => Err(error),
    }
}

/// PERCENTOF(data_subset, data_all) - quotient of two sums; #NUM! for an error
/// value in a reference or an array. The arguments are evaluated, because only
/// that tells the reference to a cell from its value.
fn percentof(args: &[Expr], ctx: &mut Evaluator, _: Mode) -> Result<Value> {
    check_arg_count("PERCENTOF", args, 2, 2)?;
    let part = part_sum(&args[0], ctx)?;
    let whole = part_sum(&args[1], ctx)?;
    Ok(match (part, whole) {
        (Some(_), Some(0.0)) => Value::error("#DIV/0!"),
        (Some(part), Some(whole)) => Value::Scalar(finite_number(part / whole)),
        _ => Value::error("#NUM!"),
    })
}

/// Whether `text` is longer than what ARABIC and DECIMAL read.
fn is_too_long(text: &str) -> bool {
    text.encode_utf16().nth(MAX_TEXT_LEN).is_some()
}

/// ARABIC(text) - value of a Roman numeral. A letter before a larger one is
/// subtracted, also when the numeral is not a regular one.
fn fn_arabic(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ARABIC", args, 1, 1)?;
    let text = coerce_to_string(&ctx.eval_expr(&args[0])?);
    if is_too_long(&text) {
        return error_result("#VALUE!");
    }
    let numeral = text.trim_matches([' ', '\t', '\n', '\r']);
    if numeral.is_empty() {
        return Ok(CellValue::Number(0.0));
    }
    let (sign, letters) = match numeral.strip_prefix('-') {
        Some("") => return error_result("#NUM!"),
        Some(letters) => (-1.0, letters),
        None => (1.0, numeral),
    };
    let mut sum = 0.0;
    let mut largest = 0.0;
    for letter in letters.chars().rev() {
        let value = match letter.to_ascii_uppercase() {
            'I' => 1.0,
            'V' => 5.0,
            'X' => 10.0,
            'L' => 50.0,
            'C' => 100.0,
            'D' => 500.0,
            'M' => 1000.0,
            _ => return error_result("#VALUE!"),
        };
        if value < largest {
            sum -= value;
        } else {
            sum += value;
            largest = value;
        }
    }
    Ok(CellValue::Number(sign * sum))
}

/// The symbols of Roman numerals with their values, from the largest one.
const ROMAN_SYMBOLS: [(char, u32); 7] = [
    ('M', 1000),
    ('D', 500),
    ('C', 100),
    ('L', 50),
    ('X', 10),
    ('V', 5),
    ('I', 1),
];

/// The Roman numeral of `number`, below 4000. `form` is the number of smaller
/// symbols that a 4 or 9 may skip to become shorter: 0 is the classic form.
fn roman_numeral(mut number: u32, form: usize) -> String {
    let mut numeral = String::new();
    for (index, &(symbol, unit)) in ROMAN_SYMBOLS.iter().enumerate().step_by(2) {
        let digit = number / unit;
        let larger = |steps: usize| {
            index
                .checked_sub(steps)
                .and_then(|index| ROMAN_SYMBOLS.get(index))
                .copied()
        };
        let subtracted = match digit {
            4 => larger(1),
            9 => larger(2),
            _ => None,
        };
        if let Some((minuend, value)) = subtracted {
            let (subtrahend, less) = ROMAN_SYMBOLS
                .iter()
                .skip(index)
                .take(form + 1)
                .take_while(|(_, less)| value - less <= number)
                .last()
                .copied()
                .unwrap_or((symbol, unit));
            numeral.push(subtrahend);
            numeral.push(minuend);
            number -= value - less;
        } else {
            if let Some((five, _)) = larger(1).filter(|_| digit >= 5) {
                numeral.push(five);
            }
            let ones = if index == 0 { digit } else { digit % 5 };
            numeral.extend((0..ones).map(|_| symbol));
            number %= unit;
        }
    }
    numeral
}

/// ROMAN(number, \[form\]) - Roman numeral of a number up to 3999. The form
/// goes from 0, the classic one, to 4; TRUE is 0 and FALSE is 4.
fn fn_roman(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ROMAN", args, 1, 2)?;
    let number = ctx.eval_number(&args[0])?;
    let form = match args.get(1) {
        Some(form) => match ctx.eval_expr(form)? {
            CellValue::Bool(classic) => f64::from(u8::from(!classic) * 4),
            value => ctx.number(&value)?,
        },
        None => 0.0,
    };
    match (
        checked_trunc_i64(number, 0, 3999),
        checked_trunc_i64(form, 0, 4),
    ) {
        (Some(number), Some(form)) => {
            finished_text(ctx, roman_numeral(number as u32, form as usize))
        }
        _ => error_result("#VALUE!"),
    }
}

/// The base that BASE and DECIMAL take: 2 to 36.
fn radix(value: f64) -> Option<u32> {
    checked_trunc_i64(value, 2, 36).and_then(|radix| u32::try_from(radix).ok())
}

/// BASE(number, radix, \[min_length\]) - digits of a number below 2^53 in
/// another base, with zeros in front up to a length
fn fn_base(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("BASE", args, 2, 3)?;
    let number = ctx.eval_number(&args[0])?;
    let base = ctx.eval_number(&args[1])?;
    let min_length = match args.get(2) {
        None | Some(Expr::Missing) => 1.0,
        Some(length) => ctx.eval_number(length)?,
    };
    let (Some(base), Some(length)) = (
        radix(base),
        checked_trunc_i64(min_length, 0, MAX_TEXT_LEN as i64),
    ) else {
        return error_result("#NUM!");
    };
    if number < 0.0 || min_length < 0.0 || number.trunc() >= MAX_INTEGER {
        return error_result("#NUM!");
    }
    check_text_bytes(ctx, MAX_TEXT_LEN)?;
    let mut rest = number as u64;
    let mut digits = Vec::new();
    while rest > 0 {
        let digit = (rest % u64::from(base)) as u32;
        digits.extend(char::from_digit(digit, base));
        rest /= u64::from(base);
    }
    let zeros = (length as usize).saturating_sub(digits.len());
    let text = (0..zeros)
        .map(|_| '0')
        .chain(digits.into_iter().rev())
        .map(|digit| digit.to_ascii_uppercase())
        .collect();
    finished_text(ctx, text)
}

/// The digits of `text` in the base `radix`, without the marks that Excel
/// ignores: `0x` or `x` in front and `h` behind for 16, `b` behind for 2. A
/// mark behind needs a digit other than 0 or a mark in front.
fn digits_of(text: &str, radix: u32) -> &str {
    let text = text.trim_start_matches([' ', '\t']);
    let (marked, suffix) = match radix {
        2 => (None, ['b', 'B']),
        16 => {
            let marked = ["0x", "0X", "x", "X"]
                .iter()
                .find_map(|mark| text.strip_prefix(mark));
            (marked, ['h', 'H'])
        }
        _ => return text,
    };
    let digits = marked.unwrap_or(text);
    digits
        .strip_suffix(suffix)
        .filter(|digits| marked.is_some() || digits.chars().any(|digit| digit != '0'))
        .unwrap_or(digits)
}

/// DECIMAL(text, radix) - number that digits in another base stand for
fn fn_decimal(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("DECIMAL", args, 2, 2)?;
    let text = coerce_to_string(&ctx.eval_expr(&args[0])?);
    if is_too_long(&text) {
        return error_result("#VALUE!");
    }
    let base = ctx.eval_number(&args[1])?;
    let Some(base) = radix(base) else {
        return error_result("#NUM!");
    };
    let mut number = 0.0;
    for digit in digits_of(&text, base).chars() {
        let Some(digit) = digit.to_digit(base) else {
            return error_result("#NUM!");
        };
        number = number * f64::from(base) + f64::from(digit);
    }
    Ok(finite_number(number))
}
