//! Engineering formula functions: base conversion (BIN2DEC, BIN2HEX, etc.),
//! complex numbers (COMPLEX, IMREAL, IMAGINARY, etc.), DELTA, GESTEP,
//! ERF, ERFC, CONVERT, and Bessel functions.

use std::f64::consts::{EULER_GAMMA, FRAC_2_PI, FRAC_2_SQRT_PI, FRAC_PI_2, PI};

use crate::cell::CellValue;
use crate::error::Result;
use crate::formula::ast::Expr;
use crate::formula::eval::{coerce_to_string, Evaluator};
use crate::formula::functions::complex::{
    argument, common_unit, complex, error, finished, flushed, limited, scaled, Complex,
};
use crate::formula::functions::conversion::{checked_trunc_i32_in, checked_trunc_i64};
use crate::formula::functions::{
    check_arg_count, finished_text, finite_number_or_num_error, FlatArgs,
};

/// The value of the argument `arg`: #N/A for an omitted one, and #VALUE! for a
/// logical value.
fn value(arg: &Expr, ctx: &mut Evaluator) -> Result<CellValue> {
    if matches!(arg, Expr::Missing) {
        return error("#N/A");
    }
    match ctx.eval_expr(arg)? {
        CellValue::Bool(_) => error("#VALUE!"),
        value => Ok(value),
    }
}

/// [`value`] as a number.
fn number(arg: &Expr, ctx: &mut Evaluator) -> Result<f64> {
    let value = value(arg, ctx)?;
    ctx.number(&value)
}

/// The argument `index` as a number, or `None` when it is omitted.
fn optional_number(args: &[Expr], index: usize, ctx: &mut Evaluator) -> Result<Option<f64>> {
    match args.get(index) {
        None | Some(Expr::Missing) => Ok(None),
        Some(arg) => number(arg, ctx).map(Some),
    }
}

/// Most digits of a number in another base, and of the argument `places`.
const MAX_DIGITS: usize = 10;

/// A base other than 10. Numbers in it have at most [`MAX_DIGITS`] digits, and
/// those with all of them and the highest bit set are negative.
#[derive(Clone, Copy)]
struct Base {
    radix: u32,
    bits_per_digit: u32,
}

const BINARY: Base = Base {
    radix: 2,
    bits_per_digit: 1,
};
const OCTAL: Base = Base {
    radix: 8,
    bits_per_digit: 3,
};
const HEXADECIMAL: Base = Base {
    radix: 16,
    bits_per_digit: 4,
};

impl Base {
    /// One more than the largest number, which is also the size of the smallest.
    fn limit(self) -> i64 {
        1 << (self.bits_per_digit * MAX_DIGITS as u32 - 1)
    }

    /// The number with the digits that the argument `arg` gives as text or as a
    /// number; 0 for text without characters. #NUM! for anything else.
    fn read(self, arg: &Expr, ctx: &mut Evaluator) -> Result<i64> {
        let digits = coerce_to_string(&value(arg, ctx)?);
        if digits.is_empty() {
            return Ok(0);
        }
        if digits.len() > MAX_DIGITS || !digits.chars().all(|c| c.is_digit(self.radix)) {
            return error("#NUM!");
        }
        let Ok(number) = i64::from_str_radix(&digits, self.radix) else {
            return error("#NUM!");
        };
        Ok(if number >= self.limit() {
            number - 2 * self.limit()
        } else {
            number
        })
    }

    /// The digits of `number`, filled with zeros to `places` digits. A negative
    /// number always has all digits. #NUM! for a number that does not fit.
    fn write(self, number: i64, places: Option<usize>, ctx: &Evaluator) -> Result<CellValue> {
        if !(-self.limit()..self.limit()).contains(&number) {
            return error("#NUM!");
        }
        let bits = if number < 0 {
            number + 2 * self.limit()
        } else {
            number
        };
        let digits = match self.radix {
            2 => format!("{bits:b}"),
            8 => format!("{bits:o}"),
            _ => format!("{bits:X}"),
        };
        let width = match places {
            Some(places) if number >= 0 => places,
            _ => digits.len(),
        };
        if digits.len() > width {
            return error("#NUM!");
        }
        finished_text(ctx, format!("{digits:0>width$}"))
    }
}

/// The argument `index`, the number of digits of a result: a number from 1 to
/// 10, or `None` when it is omitted.
fn places(args: &[Expr], index: usize, ctx: &mut Evaluator) -> Result<Option<usize>> {
    let Some(places) = optional_number(args, index, ctx)? else {
        return Ok(None);
    };
    match checked_trunc_i64(places, 1, MAX_DIGITS as i64) {
        Some(places) => Ok(Some(places as usize)),
        None => error("#NUM!"),
    }
}

/// The function `name`, which writes a number of the base `from`, or a decimal
/// number, in the base `to`. Excel reads the places first.
fn converted(
    name: &str,
    args: &[Expr],
    ctx: &mut Evaluator,
    from: Option<Base>,
    to: Base,
) -> Result<CellValue> {
    check_arg_count(name, args, 1, 2)?;
    let places = places(args, 1, ctx)?;
    let number = match from {
        Some(base) => base.read(&args[0], ctx)?,
        None => {
            let number = number(&args[0], ctx)?;
            match checked_trunc_i64(number, -to.limit(), to.limit() - 1) {
                Some(number) => number,
                None => return error("#NUM!"),
            }
        }
    };
    to.write(number, places, ctx)
}

/// The function `name`, which gives a number of the base `from` as a number.
fn to_decimal(name: &str, args: &[Expr], ctx: &mut Evaluator, from: Base) -> Result<CellValue> {
    check_arg_count(name, args, 1, 1)?;
    Ok(CellValue::Number(from.read(&args[0], ctx)? as f64))
}

/// BIN2DEC(number)
pub fn fn_bin2dec(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    to_decimal("BIN2DEC", args, ctx, BINARY)
}

/// BIN2HEX(number, \[places\])
pub fn fn_bin2hex(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    converted("BIN2HEX", args, ctx, Some(BINARY), HEXADECIMAL)
}

/// BIN2OCT(number, \[places\])
pub fn fn_bin2oct(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    converted("BIN2OCT", args, ctx, Some(BINARY), OCTAL)
}

/// DEC2BIN(number, \[places\])
pub fn fn_dec2bin(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    converted("DEC2BIN", args, ctx, None, BINARY)
}

/// DEC2HEX(number, \[places\])
pub fn fn_dec2hex(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    converted("DEC2HEX", args, ctx, None, HEXADECIMAL)
}

/// DEC2OCT(number, \[places\])
pub fn fn_dec2oct(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    converted("DEC2OCT", args, ctx, None, OCTAL)
}

/// HEX2BIN(number, \[places\])
pub fn fn_hex2bin(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    converted("HEX2BIN", args, ctx, Some(HEXADECIMAL), BINARY)
}

/// HEX2DEC(number)
pub fn fn_hex2dec(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    to_decimal("HEX2DEC", args, ctx, HEXADECIMAL)
}

/// HEX2OCT(number, \[places\])
pub fn fn_hex2oct(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    converted("HEX2OCT", args, ctx, Some(HEXADECIMAL), OCTAL)
}

/// OCT2BIN(number, \[places\])
pub fn fn_oct2bin(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    converted("OCT2BIN", args, ctx, Some(OCTAL), BINARY)
}

/// OCT2DEC(number)
pub fn fn_oct2dec(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    to_decimal("OCT2DEC", args, ctx, OCTAL)
}

/// OCT2HEX(number, \[places\])
pub fn fn_oct2hex(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    converted("OCT2HEX", args, ctx, Some(OCTAL), HEXADECIMAL)
}

/// DELTA(number1, \[number2\]) - 1 when both numbers are exactly equal
pub fn fn_delta(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("DELTA", args, 1, 2)?;
    let second = optional_number(args, 1, ctx)?.unwrap_or(0.0);
    let first = number(&args[0], ctx)?;
    Ok(CellValue::Number(f64::from(first == second)))
}

/// GESTEP(number, \[step\]) - 1 when the number is not below the step
pub fn fn_gestep(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("GESTEP", args, 1, 2)?;
    let step = optional_number(args, 1, ctx)?.unwrap_or(0.0);
    let number = number(&args[0], ctx)?;
    Ok(CellValue::Number(f64::from(number >= step)))
}

/// The work of ERF and ERFC, in steps of the evaluation budget.
const ERF_WORK: u64 = 2;

/// ERF(lower_limit, \[upper_limit\])
pub fn fn_erf(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ERF", args, 1, 2)?;
    ctx.charge_evaluation_work(ERF_WORK)?;
    let lower = erf(number(&args[0], ctx)?);
    let result = match args.get(1) {
        Some(upper) => erf(number(upper, ctx)?) - lower,
        None => lower,
    };
    Ok(CellValue::Number(flushed(result)))
}

/// ERFC(x)
pub fn fn_erfc(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ERFC", args, 1, 1)?;
    ctx.charge_evaluation_work(ERF_WORK)?;
    let x = number(&args[0], ctx)?;
    Ok(CellValue::Number(flushed(erfc(x))))
}

/// COMPLEX(real_num, i_num, \[suffix\])
pub fn fn_complex(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("COMPLEX", args, 2, 3)?;
    let unit = match args.get(2) {
        None | Some(Expr::Missing) => None,
        Some(suffix) => match coerce_to_string(&value(suffix, ctx)?).as_str() {
            "" | "i" => None,
            "j" => Some('j'),
            _ => return error("#VALUE!"),
        },
    };
    let re = number(&args[0], ctx)?;
    let im = number(&args[1], ctx)?;
    finished(Complex { re, im }, unit, ctx)
}

/// Applies `compute` to the complex number that is the only argument of `name`.
fn of_complex(
    name: &str,
    args: &[Expr],
    ctx: &mut Evaluator,
    compute: fn(Complex) -> f64,
) -> Result<CellValue> {
    check_arg_count(name, args, 1, 1)?;
    let (number, _) = argument(&args[0], ctx)?;
    finite_number_or_num_error(flushed(compute(number)))
}

/// IMREAL(inumber)
pub fn fn_imreal(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_complex("IMREAL", args, ctx, |z| z.re)
}

/// IMAGINARY(inumber)
pub fn fn_imaginary(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_complex("IMAGINARY", args, ctx, |z| z.im)
}

/// IMABS(inumber)
pub fn fn_imabs(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_complex("IMABS", args, ctx, |z| z.re.hypot(z.im))
}

/// The angle of `z` in radians, with the rounding of Excel: from the arc tangent
/// of the quotient, moved by pi for a negative real part. An imaginary part of
/// -0 counts as 0, and the angle of 0 is 0.
fn angle(z: Complex) -> f64 {
    if z.re == 0.0 && z.im == 0.0 {
        return 0.0;
    }
    if z.re == 0.0 {
        return FRAC_PI_2.copysign(z.im);
    }
    let angle = (z.im / z.re).atan();
    if z.re > 0.0 {
        angle
    } else if z.im >= 0.0 {
        angle + PI
    } else {
        angle - PI
    }
}

/// IMARGUMENT(inumber)
pub fn fn_imargument(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("IMARGUMENT", args, 1, 1)?;
    let (number, _) = argument(&args[0], ctx)?;
    if number.re == 0.0 && number.im == 0.0 {
        return error("#DIV/0!");
    }
    Ok(CellValue::Number(flushed(angle(number))))
}

/// IMCONJUGATE(inumber)
pub fn fn_imconjugate(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("IMCONJUGATE", args, 1, 1)?;
    let (Complex { re, im }, unit) = argument(&args[0], ctx)?;
    finished(Complex { re, im: -im }, unit, ctx)
}

/// The product of two complex numbers.
fn product(a: Complex, b: Complex) -> Complex {
    Complex {
        re: a.re * b.re - a.im * b.im,
        im: a.re * b.im + a.im * b.re,
    }
}

/// The sum of two complex numbers.
fn sum(a: Complex, b: Complex) -> Complex {
    Complex {
        re: a.re + b.re,
        im: a.im + b.im,
    }
}

/// Combines all numbers in the arguments of `name` with `combine`, starting with
/// `start`; `blank` is what a blank cell counts as. An omitted argument is
/// skipped unless it is the first. The first value that is no complex number, or
/// that has another imaginary unit, gives the error.
fn folded(
    name: &str,
    args: &[Expr],
    ctx: &mut Evaluator,
    start: Complex,
    combine: fn(Complex, Complex) -> Complex,
) -> Result<CellValue> {
    check_arg_count(name, args, 1, 255)?;
    if matches!(args[0], Expr::Missing) {
        return error("#N/A");
    }
    let (mut result, mut unit) = (start, None);
    for arg in args.iter().filter(|arg| !matches!(arg, Expr::Missing)) {
        let values = FlatArgs::read(std::slice::from_ref(arg), ctx)?;
        for value in values.values() {
            let (number, own_unit) = complex(value, ctx)?;
            unit = common_unit(unit, own_unit, "#VALUE!")?;
            result = combine(result, number);
        }
        if values.holds_empty() {
            result = combine(result, Complex { re: 0.0, im: 0.0 });
        }
    }
    if !(result.re.is_finite() && result.im.is_finite()) {
        return error("#VALUE!");
    }
    finished(result, unit, ctx)
}

/// IMSUM(inumber1, \[inumber2\], ...); a blank cell counts as 0.
pub fn fn_imsum(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    folded("IMSUM", args, ctx, Complex { re: 0.0, im: 0.0 }, sum)
}

/// IMPRODUCT(inumber1, \[inumber2\], ...); a blank cell counts as 0, so
/// the product of valid numbers with a blank among them is 0.
pub fn fn_improduct(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    folded(
        "IMPRODUCT",
        args,
        ctx,
        Complex { re: 1.0, im: 0.0 },
        product,
    )
}

/// Applies `compute` to the two complex numbers in the arguments of `name`.
/// #NUM! when their imaginary units differ.
fn of_two(
    name: &str,
    args: &[Expr],
    ctx: &mut Evaluator,
    compute: fn(Complex, Complex) -> Complex,
) -> Result<CellValue> {
    check_arg_count(name, args, 2, 2)?;
    let (first, first_unit) = argument(&args[0], ctx)?;
    let (second, second_unit) = argument(&args[1], ctx)?;
    let unit = common_unit(first_unit, second_unit, "#NUM!")?;
    finished(compute(first, second), unit, ctx)
}

/// IMSUB(inumber1, inumber2)
pub fn fn_imsub(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_two("IMSUB", args, ctx, |a, b| Complex {
        re: a.re - b.re,
        im: a.im - b.im,
    })
}

/// IMDIV(inumber1, inumber2)
pub fn fn_imdiv(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    // Smith's method: the squares of the divisor could be too large.
    of_two("IMDIV", args, ctx, |a, b| {
        if b.re.abs() >= b.im.abs() {
            let ratio = b.im / b.re;
            let divisor = b.re + b.im * ratio;
            Complex {
                re: (a.re + a.im * ratio) / divisor,
                im: (a.im - a.re * ratio) / divisor,
            }
        } else {
            let ratio = b.re / b.im;
            let divisor = b.re * ratio + b.im;
            Complex {
                re: (a.re * ratio + a.im) / divisor,
                im: (a.im * ratio - a.re) / divisor,
            }
        }
    })
}

/// The complex number with the distance `size` from 0 and the angle `angle`, or
/// NaN for an angle for which Excel calculates no sine.
fn polar(size: f64, angle: f64) -> Complex {
    let angle = limited(angle);
    scaled(angle.cos(), angle.sin(), flushed(size))
}

/// `base`, which is not negative, to the power of `exponent`, with the rounding
/// that Excel has in IMPOWER: by repeated squaring for a whole exponent.
fn real_power(base: f64, exponent: f64) -> f64 {
    /// Whole numbers from here on may not be exact.
    const MAX_WHOLE: f64 = 9_007_199_254_740_992.0;
    let size = exponent.abs();
    let power = if size == 0.5 {
        base.sqrt()
    } else if size.fract() == 0.0 && size < MAX_WHOLE {
        let (mut power, mut square, mut rest) = (1.0, base, size as u64);
        while rest > 0 {
            if rest % 2 == 1 {
                power *= square;
            }
            square *= square;
            rest /= 2;
        }
        power
    } else {
        (size * base.ln()).exp()
    };
    if exponent < 0.0 {
        1.0 / power
    } else {
        power
    }
}

/// IMPOWER(inumber, number)
pub fn fn_impower(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("IMPOWER", args, 2, 2)?;
    let (base, unit) = argument(&args[0], ctx)?;
    let exponent = number(&args[1], ctx)?;
    if base.re == 0.0 && base.im == 0.0 {
        return if exponent > 0.0 {
            finished(base, unit, ctx)
        } else {
            error("#NUM!")
        };
    }
    let square = base.re * base.re + base.im * base.im;
    let size = if square.is_normal() {
        square.sqrt()
    } else {
        base.re.hypot(base.im)
    };
    let result = polar(real_power(size, exponent), angle(base) * exponent);
    finished(result, unit, ctx)
}

/// IMSQRT(inumber) - 0 or #NUM! when the squares of the parts are too small or
/// too large, as in Excel
pub fn fn_imsqrt(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("IMSQRT", args, 1, 1)?;
    let (number, unit) = argument(&args[0], ctx)?;
    let square = flushed(number.re * number.re + number.im * number.im);
    let result = polar(square.sqrt().sqrt(), angle(number) / 2.0);
    finished(result, unit, ctx)
}

/// The largest order of the Bessel functions. Excel gives #NUM! from 12,000,000 on
/// at the latest.
const MAX_ORDER: i32 = 10_000_000;

/// Applies `compute` to the two numbers in the arguments of `name`: x and the
/// order, which is cut to a whole number.
fn bessel(
    name: &str,
    args: &[Expr],
    ctx: &mut Evaluator,
    compute: fn(f64, i32, &Evaluator) -> Result<f64>,
) -> Result<CellValue> {
    check_arg_count(name, args, 2, 2)?;
    let x = number(&args[0], ctx)?;
    let order = number(&args[1], ctx)?;
    match checked_trunc_i32_in(order, 0, MAX_ORDER) {
        Some(n) if order >= 0.0 && x.is_finite() => {
            ctx.charge_evaluation_work(BESSEL_WORK)?;
            finite_number_or_num_error(flushed(compute(flushed(x), n, ctx)?))
        }
        _ => finite_number_or_num_error(f64::NAN),
    }
}

/// BESSELI(x, n)
pub fn fn_besseli(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    bessel("BESSELI", args, ctx, bessel_i)
}

/// BESSELJ(x, n)
pub fn fn_besselj(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    bessel("BESSELJ", args, ctx, bessel_j)
}

/// BESSELK(x, n)
pub fn fn_besselk(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    bessel("BESSELK", args, ctx, bessel_k)
}

/// BESSELY(x, n)
pub fn fn_bessely(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    bessel("BESSELY", args, ctx, bessel_y)
}

/// Magnitude from which the continued fraction replaces the power series.
const ERF_TAIL_START: f64 = 2.0;

/// Error function, rounded correctly but for the last bit.
pub(super) fn erf(x: f64) -> f64 {
    if x.abs() < ERF_TAIL_START {
        erf_series(x).high
    } else {
        (1.0 - erfc_tail(x.abs())).copysign(x)
    }
}

/// Complementary error function; keeps its relative accuracy for large `x`,
/// where `1 - erf(x)` would lose every digit.
pub(super) fn erfc(x: f64) -> f64 {
    if x.abs() < ERF_TAIL_START {
        let erf = erf_series(x);
        (1.0 - erf.high) - erf.low
    } else if x < 0.0 {
        2.0 - erfc_tail(-x)
    } else {
        erfc_tail(x)
    }
}

/// A number with about 32 digits: the sum of two parts, of which the low one is
/// at most half a unit in the last place of the high one.
#[derive(Clone, Copy)]
struct Double {
    high: f64,
    low: f64,
}

impl From<f64> for Double {
    fn from(high: f64) -> Self {
        Self { high, low: 0.0 }
    }
}

impl Double {
    /// The sum of `high` and the not larger `low`.
    fn new(high: f64, low: f64) -> Self {
        let sum = high + low;
        Self {
            high: sum,
            low: low - (sum - high),
        }
    }

    fn plus(self, other: Self) -> Self {
        let sum = self.high + other.high;
        let part = sum - self.high;
        let lost = (self.high - (sum - part)) + (other.high - part);
        Self::new(sum, lost + self.low + other.low)
    }

    fn times(self, other: Self) -> Self {
        let high = self.high * other.high;
        let lost = self.high.mul_add(other.high, -high);
        Self::new(high, lost + (self.high * other.low + self.low * other.high))
    }

    fn over(self, divisor: f64) -> Self {
        let high = self.high / divisor;
        let rest = high.mul_add(-divisor, self.high) + self.low;
        Self::new(high, rest / divisor)
    }
}

/// Maclaurin series of erf for small `|x|` (Abramowitz and Stegun 7.1.5). The terms
/// nearly cancel out from 1 on, which costs few of the 32 digits.
fn erf_series(x: f64) -> Double {
    let x = Double::from(x);
    let square = x.times(x);
    let (mut term, mut sum) = (x, x);
    // 60 terms reach full precision at |x| = 2.
    for n in 1_i32..=60 {
        term = term.times(square).over(-f64::from(n));
        sum = sum.plus(term.over(f64::from(2 * n + 1)));
        if term.high.abs() < 1e-34 * sum.high.abs() {
            break;
        }
    }
    sum.times(Double {
        high: FRAC_2_SQRT_PI,
        low: 1.533545961316588e-17,
    })
}

/// Continued fraction of erfc for `x >= 2` (Abramowitz and Stegun 7.1.14),
/// evaluated from the innermost level outward.
fn erfc_tail(x: f64) -> f64 {
    // 60 levels reach full precision at x = 2; larger x converge faster.
    let denominator = (1_i32..=60)
        .rev()
        .fold(x, |inner, level| x + f64::from(level) / 2.0 / inner);
    FRAC_2_SQRT_PI / 2.0 * (-x * x).exp() / denominator
}

/// CONVERT(number, from_unit, to_unit)
pub fn fn_convert(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("CONVERT", args, 3, 3)?;
    let number = number(&args[0], ctx)?;
    let from = coerce_to_string(&value(&args[1], ctx)?);
    let to = coerce_to_string(&value(&args[2], ctx)?);
    match (Unit::parse(&from), Unit::parse(&to)) {
        (Some(from), Some(to)) if from.quantity == to.quantity => {
            finite_number_or_num_error(flushed(from.convert(number, to)))
        }
        _ => error("#N/A"),
    }
}

/// What a unit measures.
#[derive(Clone, Copy, PartialEq)]
enum Quantity {
    Area,
    Energy,
    Force,
    Information,
    Length,
    Magnetism,
    Mass,
    Power,
    Pressure,
    Speed,
    Temperature,
    Time,
    Volume,
}

/// A unit of CONVERT.
#[derive(Clone, Copy)]
struct Unit {
    quantity: Quantity,
    /// Its size in the unit that has the size 1 in the same quantity.
    size: f64,
    /// What it reads at 0 degrees Celsius, in degrees Celsius; 0 for a unit of
    /// anything but a temperature.
    zero: f64,
    /// The power to which a metric prefix is raised, or 0 when the unit takes none.
    prefix_power: i32,
}

/// The metric prefixes and their powers of 10. `e` is an older sign for `da`.
const METRIC_PREFIXES: [(&str, i32); 21] = [
    ("Y", 24),
    ("Z", 21),
    ("E", 18),
    ("P", 15),
    ("T", 12),
    ("G", 9),
    ("M", 6),
    ("k", 3),
    ("h", 2),
    ("da", 1),
    ("e", 1),
    ("d", -1),
    ("c", -2),
    ("m", -3),
    ("u", -6),
    ("n", -9),
    ("p", -12),
    ("f", -15),
    ("a", -18),
    ("z", -21),
    ("y", -24),
];

/// The prefixes of units of information and their powers of 2.
const BINARY_PREFIXES: [(&str, i32); 8] = [
    ("Yi", 80),
    ("Zi", 70),
    ("Ei", 60),
    ("Pi", 50),
    ("Ti", 40),
    ("Gi", 30),
    ("Mi", 20),
    ("ki", 10),
];

impl Unit {
    /// The unit `text`, with or without a prefix. Capital and small letters differ.
    fn parse(text: &str) -> Option<Self> {
        if let Some(unit) = Self::named(text) {
            return Some(unit);
        }
        let prefixed = |(prefix, exponent): &(&str, i32), base: f64| {
            let unit = Self::named(text.strip_prefix(prefix)?)?;
            let is_allowed =
                unit.prefix_power > 0 && (base == 10.0 || unit.quantity == Quantity::Information);
            is_allowed.then(|| Self {
                size: unit.size * base.powi(exponent * unit.prefix_power),
                ..unit
            })
        };
        METRIC_PREFIXES
            .iter()
            .find_map(|prefix| prefixed(prefix, 10.0))
            .or_else(|| {
                BINARY_PREFIXES
                    .iter()
                    .find_map(|prefix| prefixed(prefix, 2.0))
            })
    }

    /// The unit `name` without a prefix.
    fn named(name: &str) -> Option<Self> {
        use Quantity::{
            Area, Energy, Force, Information, Length, Magnetism, Mass, Power, Pressure, Speed,
            Temperature, Time, Volume,
        };
        const INCH: f64 = 0.0254;
        const FOOT: f64 = 12.0 * INCH;
        const MILE: f64 = 5280.0 * FOOT;
        const NAUTICAL_MILE: f64 = 1852.0;
        const POINT: f64 = INCH / 72.0;
        const LIGHT_YEAR: f64 = 9_460_730_472_580_800.0;
        const SURVEY_FOOT: f64 = 1200.0 / 3937.0;
        /// In grams.
        const POUND: f64 = 453.59237;
        const STANDARD_GRAVITY: f64 = 9.80665;
        const POUND_FORCE: f64 = POUND / 1000.0 * STANDARD_GRAVITY;
        const ATMOSPHERE: f64 = 101_325.0;
        const HORSEPOWER: f64 = 550.0 * FOOT * POUND_FORCE;
        const HOUR: f64 = 3600.0;
        /// Liters in a cubic meter.
        const LITERS: f64 = 1000.0;
        const CUBIC_INCH: f64 = INCH * INCH * INCH * LITERS;
        const CUBIC_FOOT: f64 = 1728.0 * CUBIC_INCH;
        const GALLON: f64 = 231.0 * CUBIC_INCH;
        const IMPERIAL_GALLON: f64 = 4.54609;
        const DEGREE_FAHRENHEIT: f64 = 5.0 / 9.0;
        const ABSOLUTE_ZERO: f64 = 273.15;

        let (quantity, size, prefix_power) = match name {
            // In grams.
            "g" => (Mass, 1.0, 1),
            "u" => (Mass, 1.660538782e-24, 1),
            "sg" => (Mass, POUND * STANDARD_GRAVITY / FOOT, 0),
            "lbm" => (Mass, POUND, 0),
            "ozm" => (Mass, POUND / 16.0, 0),
            "grain" => (Mass, POUND / 7000.0, 0),
            "stone" => (Mass, 14.0 * POUND, 0),
            "cwt" | "shweight" => (Mass, 100.0 * POUND, 0),
            "uk_cwt" | "lcwt" | "hweight" => (Mass, 112.0 * POUND, 0),
            "ton" => (Mass, 2000.0 * POUND, 0),
            "uk_ton" | "LTON" | "brton" => (Mass, 2240.0 * POUND, 0),

            // In meters.
            "m" => (Length, 1.0, 1),
            "ang" => (Length, 1e-10, 1),
            "ly" => (Length, LIGHT_YEAR, 1),
            "parsec" | "pc" => (Length, 3.0856775812815532e16, 1),
            "in" => (Length, INCH, 0),
            "ft" => (Length, FOOT, 0),
            "yd" => (Length, 3.0 * FOOT, 0),
            "ell" => (Length, 45.0 * INCH, 0),
            "mi" => (Length, MILE, 0),
            "survey_mi" => (Length, 5280.0 * SURVEY_FOOT, 0),
            "Nmi" => (Length, NAUTICAL_MILE, 0),
            "Picapt" | "Pica" => (Length, POINT, 0),
            "pica" => (Length, INCH / 6.0, 0),

            // In seconds.
            "sec" | "s" => (Time, 1.0, 1),
            "min" | "mn" => (Time, 60.0, 0),
            "hr" => (Time, HOUR, 0),
            "day" | "d" => (Time, 24.0 * HOUR, 0),
            "yr" => (Time, 365.25 * 24.0 * HOUR, 0),

            // In meters per second.
            "m/s" | "m/sec" => (Speed, 1.0, 1),
            "m/h" | "m/hr" => (Speed, 1.0 / HOUR, 1),
            "mph" => (Speed, MILE / HOUR, 1),
            "kn" => (Speed, NAUTICAL_MILE / HOUR, 0),
            "admkn" => (Speed, 6080.0 * FOOT / HOUR, 0),

            // In square meters.
            "m2" | "m^2" => (Area, 1.0, 2),
            "ang2" | "ang^2" => (Area, 1e-20, 2),
            "ar" => (Area, 100.0, 1),
            "ha" => (Area, 10_000.0, 0),
            "Morgen" => (Area, 2500.0, 0),
            "in2" | "in^2" => (Area, INCH * INCH, 0),
            "ft2" | "ft^2" => (Area, FOOT * FOOT, 0),
            "yd2" | "yd^2" => (Area, 9.0 * FOOT * FOOT, 0),
            "mi2" | "mi^2" => (Area, MILE * MILE, 0),
            "Nmi2" | "Nmi^2" => (Area, NAUTICAL_MILE * NAUTICAL_MILE, 0),
            "ly2" | "ly^2" => (Area, LIGHT_YEAR * LIGHT_YEAR, 0),
            "Picapt2" | "Picapt^2" | "Pica2" | "Pica^2" => (Area, POINT * POINT, 0),
            "uk_acre" => (Area, 43_560.0 * FOOT * FOOT, 0),
            "us_acre" => (Area, 43_560.0 * SURVEY_FOOT * SURVEY_FOOT, 0),

            // In liters.
            "l" | "L" | "lt" => (Volume, 1.0, 1),
            "m3" | "m^3" => (Volume, LITERS, 3),
            "ang3" | "ang^3" => (Volume, 1e-30 * LITERS, 3),
            "in3" | "in^3" => (Volume, CUBIC_INCH, 0),
            "ft3" | "ft^3" => (Volume, CUBIC_FOOT, 0),
            "yd3" | "yd^3" => (Volume, 27.0 * CUBIC_FOOT, 0),
            "mi3" | "mi^3" => (Volume, MILE * MILE * MILE * LITERS, 0),
            "Nmi3" | "Nmi^3" => (
                Volume,
                NAUTICAL_MILE * NAUTICAL_MILE * NAUTICAL_MILE * LITERS,
                0,
            ),
            "ly3" | "ly^3" => (Volume, LIGHT_YEAR * LIGHT_YEAR * LIGHT_YEAR * LITERS, 0),
            "Picapt3" | "Picapt^3" | "Pica3" | "Pica^3" => {
                (Volume, POINT * POINT * POINT * LITERS, 0)
            }
            "gal" => (Volume, GALLON, 0),
            "qt" => (Volume, GALLON / 4.0, 0),
            "pt" | "us_pt" => (Volume, GALLON / 8.0, 0),
            "cup" => (Volume, GALLON / 16.0, 0),
            "oz" => (Volume, GALLON / 128.0, 0),
            "tbs" => (Volume, GALLON / 256.0, 0),
            "tsp" => (Volume, GALLON / 768.0, 0),
            "tspm" => (Volume, 0.005, 0),
            "uk_gal" => (Volume, IMPERIAL_GALLON, 0),
            "uk_qt" => (Volume, IMPERIAL_GALLON / 4.0, 0),
            "uk_pt" => (Volume, IMPERIAL_GALLON / 8.0, 1),
            "barrel" => (Volume, 42.0 * GALLON, 0),
            "bushel" => (Volume, 2150.42 * CUBIC_INCH, 0),
            "regton" | "GRT" => (Volume, 100.0 * CUBIC_FOOT, 0),
            "MTON" => (Volume, 40.0 * CUBIC_FOOT, 0),

            // In joules.
            "J" => (Energy, 1.0, 1),
            "e" => (Energy, 1e-7, 1),
            "c" => (Energy, 4.184, 1),
            "cal" => (Energy, 4.1868, 1),
            "eV" | "ev" => (Energy, 1.602176487e-19, 1),
            "Wh" | "wh" => (Energy, HOUR, 1),
            "HPh" | "hh" => (Energy, HORSEPOWER * HOUR, 0),
            "flb" => (Energy, FOOT * POUND_FORCE, 0),
            "BTU" | "btu" => (Energy, 1055.05585262, 0),

            // In watts.
            "W" | "w" => (Power, 1.0, 1),
            "HP" | "h" => (Power, HORSEPOWER, 0),
            "PS" => (Power, 75.0 * STANDARD_GRAVITY, 0),

            // In newtons.
            "N" => (Force, 1.0, 1),
            "dyn" | "dy" => (Force, 1e-5, 1),
            "pond" => (Force, STANDARD_GRAVITY / 1000.0, 1),
            "lbf" => (Force, POUND_FORCE, 0),

            // In pascals.
            "Pa" | "p" => (Pressure, 1.0, 1),
            "atm" | "at" => (Pressure, ATMOSPHERE, 1),
            "mmHg" => (Pressure, 133.322, 1),
            "Torr" => (Pressure, ATMOSPHERE / 760.0, 0),
            "psi" => (Pressure, POUND_FORCE / (INCH * INCH), 0),

            // In teslas.
            "T" => (Magnetism, 1.0, 1),
            "ga" => (Magnetism, 1e-4, 1),

            // In bits.
            "bit" => (Information, 1.0, 1),
            "byte" => (Information, 8.0, 1),

            // In degrees Celsius.
            "C" | "cel" | "Reau" | "F" | "fah" | "Rank" | "K" | "kel" => {
                let (size, zero, prefix_power) = match name {
                    "C" | "cel" => (1.0, 0.0, 0),
                    "Reau" => (1.25, 0.0, 0),
                    "F" | "fah" => (DEGREE_FAHRENHEIT, 32.0 * DEGREE_FAHRENHEIT, 0),
                    "Rank" => (DEGREE_FAHRENHEIT, ABSOLUTE_ZERO, 0),
                    _ => (1.0, ABSOLUTE_ZERO, 1),
                };
                return Some(Self {
                    quantity: Temperature,
                    size,
                    zero,
                    prefix_power,
                });
            }
            _ => return None,
        };
        Some(Self {
            quantity,
            size,
            zero: 0.0,
            prefix_power,
        })
    }

    /// `number` of this unit in the unit `to` of the same quantity.
    fn convert(self, number: f64, to: Self) -> f64 {
        if self.zero == to.zero {
            number * (self.size / to.size)
        } else {
            (number * self.size - (self.zero - to.zero)) / to.size
        }
    }
}

/// From here on the asymptotic expansions for a large x have all digits.
const LARGE_X: f64 = 25.0;

/// The work of a series or an integral below, in steps of the evaluation budget. What
/// grows with the order comes on top.
const BESSEL_WORK: u64 = 8;

/// Ceiling of the terms of a power series. The most are 477, at the largest `x` for
/// which e^x is a number.
const MAX_TERMS: i32 = 1_000;

/// (x/2)^n / n! and the terms that follow it in the power series of I_n for a
/// `sign` of 1, or of J_n for a `sign` of -1 and an `x` up to 1.
fn power_series(x: f64, n: i32, sign: f64) -> f64 {
    let half = x / 2.0;
    let mut term = 1.0;
    for factor in 1..=n {
        term *= half / f64::from(factor);
        if term == 0.0 {
            return 0.0;
        }
    }
    let mut sum = term;
    for k in 1..=MAX_TERMS {
        term *= sign * (half / f64::from(k)) * (half / (f64::from(k) + f64::from(n)));
        sum += term;
        if term.abs() <= 1e-18 * sum.abs() {
            break;
        }
    }
    sum
}

/// J_n, J_0, and J_1, and the sums over other orders that Y_0 and Y_1 take.
struct Orders {
    j: f64,
    j0: f64,
    j1: f64,
    /// J_2 / 1 - J_4 / 2 + J_6 / 3 ... with the signs changed.
    even: f64,
    /// 3 J_3 / (1 * 2) - 5 J_5 / (2 * 3) ... with the signs changed.
    odd: f64,
}

/// [`Orders`] at `x`, which is more than 0, for a `n` from about `x` on or a small
/// `x`: from the power series, or by recurrence from a high order down to 0, where
/// J_0 + 2 (J_2 + J_4 + ...) is 1.
fn orders(x: f64, n: i32, ctx: &Evaluator) -> Result<Orders> {
    /// Between steps the numbers stay below this one.
    const TOO_LARGE: f64 = 1e250;
    if x < 1.0 {
        let mut orders = Orders {
            j: power_series(x, n, -1.0),
            j0: power_series(x, 0, -1.0),
            j1: power_series(x, 1, -1.0),
            even: 0.0,
            odd: 0.0,
        };
        for k in (1..=8).rev() {
            let sign = if k % 2 == 0 { 1.0 } else { -1.0 };
            let k_value = f64::from(k);
            let scale = (2.0 * k_value + 1.0) / (k_value * (k_value + 1.0));
            orders.even += sign / k_value * power_series(x, 2 * k, -1.0);
            orders.odd += sign * scale * power_series(x, 2 * k + 1, -1.0);
        }
        return Ok(orders);
    }
    let first = f64::from(n).max(x.floor());
    let first = (first + 30.0 + (15.0 * first.cbrt()).floor()) as i64;
    let first = first + first % 2;
    ctx.charge_evaluation_work(u64::from(n.unsigned_abs()))?;
    let (mut above, mut current) = (Double::from(0.0), Double::from(1e-290));
    let (mut sum, mut found, mut j1, mut even, mut odd) = (0.0, 0.0, 0.0, 0.0, 0.0);
    // `current` is the multiple of J_order.
    for order in (1..=first).rev() {
        let order_value = order as f64;
        let k = (order / 2) as f64;
        let value = current.high;
        let signed = if order / 2 % 2 == 0 { value } else { -value };
        if order % 2 == 0 {
            sum += 2.0 * value;
            even += signed / k;
        } else if order > 1 {
            odd += signed * (order_value / (k * (k + 1.0)));
        }
        if order == i64::from(n) {
            found = value;
        }
        if order == 1 {
            j1 = value;
        }
        let below = current.times(Double::from(2.0 * order_value)).over(x);
        (above, current) = (current, below.plus(above.over(-1.0)));
        if current.high.abs() > TOO_LARGE {
            above = above.over(TOO_LARGE);
            current = current.over(TOO_LARGE);
            for value in [&mut sum, &mut found, &mut j1, &mut even, &mut odd] {
                *value /= TOO_LARGE;
            }
        }
    }
    sum += current.high;
    if n == 0 {
        found = current.high;
    }
    Ok(Orders {
        j: found / sum,
        j0: current.high / sum,
        j1: j1 / sum,
        even: even / sum,
        odd: odd / sum,
    })
}

/// J_n and Y_n at a large `x` for an order of 0 or 1.
fn large_x_pair(x: f64, n: i32) -> (f64, f64) {
    let mu = 4.0 * f64::from(n * n);
    let (mut term, mut p, mut q) = (1.0_f64, 1.0, 0.0);
    for k in 1_i32..=40 {
        let odd = f64::from(2 * k - 1);
        term *= (mu - odd * odd) / (f64::from(k) * 8.0 * x);
        match k % 4 {
            0 => p += term,
            1 => q += term,
            2 => p -= term,
            _ => q -= term,
        }
        if term.abs() < 1e-18 {
            break;
        }
    }
    // The sine and cosine of x - (2n + 1) pi / 4, times the root of 2.
    let (sin, cos) = x.sin_cos();
    let (sin, cos) = if n == 0 {
        (sin - cos, cos + sin)
    } else {
        (-(sin + cos), sin - cos)
    };
    let scale = 1.0 / (PI * x).sqrt();
    (scale * (p * cos - q * sin), scale * (p * sin + q * cos))
}

/// The value of the order `n` from those of the orders 0 and 1 by the recurrence
/// f(k + 1) = 2k / x * f(k) - f(k - 1).
fn raised(zero: f64, one: f64, x: f64, n: i32, ctx: &Evaluator) -> Result<f64> {
    if n == 0 {
        return Ok(zero);
    }
    ctx.charge_evaluation_work(u64::from(n.unsigned_abs()) - 1)?;
    let (mut previous, mut current) = (zero, one);
    for order in 1..n {
        (previous, current) = (current, 2.0 * f64::from(order) / x * current - previous);
        if current.is_infinite() {
            break;
        }
    }
    Ok(current)
}

/// Bessel function of the first kind.
fn bessel_j(x: f64, n: i32, ctx: &Evaluator) -> Result<f64> {
    let size = limited(x).abs();
    let order = f64::from(n);
    let value = if size.is_nan() {
        return Ok(size);
    } else if size == 0.0 {
        f64::from(n == 0)
    } else if order > size && order * ((size / 2.0).ln() + 1.0 - order.ln()) < -745.0 {
        // |J_n(x)| is at most (x/2)^n / n!, which is below the smallest number.
        0.0
    } else if size > LARGE_X && order < size {
        let (zero, one) = (large_x_pair(size, 0).0, large_x_pair(size, 1).0);
        raised(zero, one, size, n, ctx)?
    } else {
        orders(size, n, ctx)?.j
    };
    Ok(if x < 0.0 && n % 2 != 0 { -value } else { value })
}

/// Bessel function of the second kind, NaN for an `x` that is not above 0.
fn bessel_y(x: f64, n: i32, ctx: &Evaluator) -> Result<f64> {
    let x = limited(x);
    if x.is_nan() || x <= 0.0 {
        return Ok(f64::NAN);
    }
    let (zero, one) = if x > LARGE_X {
        (large_x_pair(x, 0).1, large_x_pair(x, 1).1)
    } else {
        // Abramowitz and Stegun 9.1.88.
        let orders = orders(x, 0, ctx)?;
        let log = (x / 2.0).ln() + EULER_GAMMA;
        (
            FRAC_2_PI * (log * orders.j0 - 2.0 * orders.even),
            FRAC_2_PI * ((log - 1.0) * orders.j1 - orders.j0 / x - orders.odd),
        )
    };
    raised(zero, one, x, n, ctx)
}

/// Modified Bessel function of the first kind. NaN when e^|x| is too large, as in
/// Excel.
fn bessel_i(x: f64, n: i32, _: &Evaluator) -> Result<f64> {
    let size = x.abs();
    if size.exp().is_infinite() {
        return Ok(f64::NAN);
    }
    let value = power_series(size, n, 1.0);
    Ok(if x < 0.0 && n % 2 != 0 { -value } else { value })
}

/// Modified Bessel function of the second kind, NaN for an `x` that is not above 0.
fn bessel_k(x: f64, n: i32, ctx: &Evaluator) -> Result<f64> {
    /// The factor e^-x is applied in steps of e to the power of this number, so
    /// that the recurrence neither overflows nor starts with 0.
    const STEP: f64 = 256.0;
    /// Below this number the first terms of the series for K_0 and K_1 have all
    /// digits (Abramowitz and Stegun 9.6.8 and 9.6.9).
    const SMALL_X: f64 = 1e-9;
    /// Ceiling of the steps of the integral, after which e^(-x cosh t) is 0: x is at
    /// least [`SMALL_X`], and the steps become narrower for a large x.
    const MAX_STEPS: i32 = 150;
    if x <= 0.0 {
        return Ok(f64::NAN);
    }
    ctx.charge_evaluation_work(u64::try_from(n - 1).unwrap_or(0))?;
    // K_0 and K_1 times e^rest.
    let (mut previous, mut current, mut rest) = if x < SMALL_X {
        (-((x / 2.0).ln() + EULER_GAMMA), 1.0 / x, 0.0)
    } else {
        // K_n(x) is the integral of e^(-x cosh t) cosh(nt) from 0 on. The trapezoidal
        // rule has all digits with steps of this width.
        let width = (0.5 / x.sqrt()).min(0.2);
        let (mut zero, mut one) = (0.5, 0.5);
        for step in 1..=MAX_STEPS {
            let half = (f64::from(step) * width / 2.0).sinh();
            let weight = (-2.0 * x * half * half).exp();
            let part = weight * (1.0 + 2.0 * half * half);
            zero += weight;
            one += part;
            if part < 1e-18 * one {
                break;
            }
        }
        (zero * width, one * width, x)
    };
    if n == 0 {
        current = previous;
    }
    for order in 1..n {
        (previous, current) = (current, 2.0 * f64::from(order) / x * current + previous);
        // At most twice, as e^STEP is above 1E111.
        while current > 1e100 && rest > STEP {
            previous *= (-STEP).exp();
            current *= (-STEP).exp();
            rest -= STEP;
        }
        if current.is_infinite() {
            break;
        }
    }
    // Four steps turn any number below 1E100 into 0.
    while rest > STEP && current > 0.0 {
        current *= (-STEP).exp();
        rest -= STEP;
    }
    Ok(current * (-rest).exp())
}

#[cfg(test)]
mod tests {
    use crate::cell::CellValue;
    use crate::error::Result;
    use crate::formula::ast::Expr;
    use crate::formula::eval::{evaluate, CellSnapshot};
    use crate::formula::parser::parse_formula;

    fn eval(formula: &str) -> CellValue {
        let snap = CellSnapshot::new("Sheet1".to_string());
        let expr = parse_formula(formula).unwrap();
        evaluate(&expr, &snap).unwrap()
    }

    fn eval_expr(expr: &Expr) -> Result<CellValue> {
        let snap = CellSnapshot::new("Sheet1".to_string());
        evaluate(expr, &snap)
    }

    fn conversion(function: &str, number: Expr, places: f64) -> Expr {
        Expr::Function {
            name: function.to_string(),
            args: vec![number, Expr::Number(places)],
        }
    }

    fn assert_approx(result: CellValue, expected: f64, tol: f64) {
        match result {
            CellValue::Number(n) => {
                assert!((n - expected).abs() < tol, "expected ~{expected}, got {n}");
            }
            other => panic!("expected number ~{expected}, got {other:?}"),
        }
    }

    #[test]
    fn bin2dec_positive() {
        assert_approx(eval("BIN2DEC(\"1100100\")"), 100.0, 0.01);
    }

    #[test]
    fn bin2dec_negative() {
        assert_approx(eval("BIN2DEC(\"1111111111\")"), -1.0, 0.01);
    }

    #[test]
    fn bin2hex_basic() {
        assert_eq!(
            eval("BIN2HEX(\"11111011\",4)"),
            CellValue::String("00FB".to_string())
        );
    }

    #[test]
    fn bin2oct_basic() {
        assert_eq!(
            eval("BIN2OCT(\"1001\",4)"),
            CellValue::String("0011".to_string())
        );
    }

    #[test]
    fn dec2bin_basic() {
        assert_eq!(eval("DEC2BIN(9)"), CellValue::String("1001".to_string()));
    }

    #[test]
    fn dec2bin_negative() {
        assert_eq!(
            eval("DEC2BIN(-100)"),
            CellValue::String("1110011100".to_string())
        );
    }

    #[test]
    fn dec2bin_with_places() {
        assert_eq!(
            eval("DEC2BIN(9,8)"),
            CellValue::String("00001001".to_string())
        );
    }

    #[test]
    fn engineering_places_enforce_excel_width_before_formatting() {
        let cases = [
            ("BIN2HEX", Expr::String("1".to_string())),
            ("BIN2OCT", Expr::String("1".to_string())),
            ("DEC2BIN", Expr::Number(1.0)),
            ("DEC2OCT", Expr::Number(1.0)),
            ("OCT2BIN", Expr::String("1".to_string())),
            ("OCT2HEX", Expr::String("1".to_string())),
        ];

        for (function, number) in cases {
            assert_eq!(
                eval_expr(&conversion(function, number.clone(), 10.0)).unwrap(),
                CellValue::String("0000000001".to_string()),
                "{function} must accept the exact width ceiling"
            );
            for invalid_places in [
                11.0,
                1e20,
                f64::NAN,
                f64::INFINITY,
                f64::NEG_INFINITY,
                0.0,
                0.9,
                -1.0,
                -1.9,
            ] {
                assert_eq!(
                    eval_expr(&conversion(function, number.clone(), invalid_places)).unwrap(),
                    CellValue::Error("#NUM!".to_string()),
                    "{function} must reject places={invalid_places:?}"
                );
            }
            assert_eq!(
                eval_expr(&conversion(function, number, 4.9)).unwrap(),
                CellValue::String("0001".to_string()),
                "{function} must truncate fractional places"
            );
        }
    }

    #[test]
    fn engineering_negative_values_keep_ten_digits_with_valid_places() {
        let cases = [
            (
                "BIN2HEX",
                Expr::String("1111111111".to_string()),
                "FFFFFFFFFF",
            ),
            (
                "BIN2OCT",
                Expr::String("1111111111".to_string()),
                "7777777777",
            ),
            ("DEC2BIN", Expr::Number(-1.0), "1111111111"),
            ("DEC2OCT", Expr::Number(-1.0), "7777777777"),
            (
                "OCT2BIN",
                Expr::String("7777777777".to_string()),
                "1111111111",
            ),
            (
                "OCT2HEX",
                Expr::String("7777777777".to_string()),
                "FFFFFFFFFF",
            ),
        ];

        for (function, number, expected) in cases {
            assert_eq!(
                eval_expr(&conversion(function, number.clone(), 1.0)).unwrap(),
                CellValue::String(expected.to_string()),
                "{function} must ignore a valid places width for negative values"
            );
            assert_eq!(
                eval_expr(&conversion(function, number, 11.0)).unwrap(),
                CellValue::Error("#NUM!".to_string()),
                "{function} must enforce the non-overridable width ceiling"
            );
        }
    }

    #[test]
    fn decimal_engineering_numbers_use_checked_truncation() {
        for function in ["DEC2BIN", "DEC2HEX", "DEC2OCT"] {
            for invalid_number in [f64::NAN, f64::INFINITY, f64::NEG_INFINITY, 1e20] {
                assert_eq!(
                    eval_expr(&conversion(function, Expr::Number(invalid_number), 10.0)).unwrap(),
                    CellValue::Error("#NUM!".to_string()),
                    "{function} must reject number={invalid_number:?}"
                );
            }
        }

        assert_eq!(eval("DEC2BIN(9.9)"), CellValue::String("1001".to_string()));
        assert_eq!(
            eval("DEC2BIN(-1.9)"),
            CellValue::String("1111111111".to_string())
        );
        assert_eq!(eval("DEC2OCT(9.9)"), CellValue::String("11".to_string()));
        assert_eq!(
            eval("DEC2OCT(-1.9)"),
            CellValue::String("7777777777".to_string())
        );
    }

    #[test]
    fn dec2hex_basic() {
        assert_eq!(eval("DEC2HEX(100)"), CellValue::String("64".to_string()));
    }

    #[test]
    fn dec2hex_negative() {
        let result = eval("DEC2HEX(-54)");
        assert_eq!(result, CellValue::String("FFFFFFFFCA".to_string()));
    }

    #[test]
    fn dec2oct_basic() {
        assert_eq!(eval("DEC2OCT(58)"), CellValue::String("72".to_string()));
    }

    #[test]
    fn dec2oct_negative() {
        // DEC2OCT(-1) should produce 7777777777 (10-digit, 30-bit two's complement)
        assert_eq!(
            eval("DEC2OCT(-1)"),
            CellValue::String("7777777777".to_string())
        );
        // DEC2OCT(-536870912) is the minimum value
        assert_eq!(
            eval("DEC2OCT(-536870912)"),
            CellValue::String("4000000000".to_string())
        );
    }

    #[test]
    fn hex2bin_basic() {
        assert_eq!(
            eval("HEX2BIN(\"F\",8)"),
            CellValue::String("00001111".to_string())
        );
    }

    #[test]
    fn hex2dec_basic() {
        assert_approx(eval("HEX2DEC(\"A5\")"), 165.0, 0.01);
    }

    #[test]
    fn hex2dec_negative() {
        assert_approx(eval("HEX2DEC(\"FFFFFFFFFF\")"), -1.0, 0.01);
    }

    #[test]
    fn hex2oct_basic() {
        assert_eq!(
            eval("HEX2OCT(\"F\",3)"),
            CellValue::String("017".to_string())
        );
    }

    #[test]
    fn oct2bin_basic() {
        assert_eq!(
            eval("OCT2BIN(\"3\",4)"),
            CellValue::String("0011".to_string())
        );
    }

    #[test]
    fn oct2bin_negative() {
        // 7777777000 octal = -512 decimal -> 10-bit binary 1000000000
        assert_eq!(
            eval("OCT2BIN(\"7777777000\")"),
            CellValue::String("1000000000".to_string())
        );
        // 7777777776 octal = -2 decimal -> 1111111110
        assert_eq!(
            eval("OCT2BIN(\"7777777776\")"),
            CellValue::String("1111111110".to_string())
        );
        // 7777777777 octal = -1 decimal -> 1111111111
        assert_eq!(
            eval("OCT2BIN(\"7777777777\")"),
            CellValue::String("1111111111".to_string())
        );
    }

    #[test]
    fn oct2dec_basic() {
        assert_approx(eval("OCT2DEC(\"54\")"), 44.0, 0.01);
    }

    #[test]
    fn oct2dec_negative() {
        // 7777777777 octal = -1 decimal (30-bit two's complement)
        assert_approx(eval("OCT2DEC(\"7777777777\")"), -1.0, 0.01);
        // 4000000000 octal = -536870912 decimal
        assert_approx(eval("OCT2DEC(\"4000000000\")"), -536_870_912.0, 0.01);
        // 7777777000 octal = -512 decimal
        assert_approx(eval("OCT2DEC(\"7777777000\")"), -512.0, 0.01);
    }

    #[test]
    fn oct2dec_positive_boundary() {
        // 3777777777 octal = 536870911 (max positive in 30-bit two's complement)
        assert_approx(eval("OCT2DEC(\"3777777777\")"), 536_870_911.0, 0.01);
    }

    #[test]
    fn oct2hex_basic() {
        assert_eq!(
            eval("OCT2HEX(\"100\",4)"),
            CellValue::String("0040".to_string())
        );
    }

    #[test]
    fn oct2hex_negative() {
        // 7777777777 octal = -1 decimal -> FFFFFFFFFF hex
        assert_eq!(
            eval("OCT2HEX(\"7777777777\")"),
            CellValue::String("FFFFFFFFFF".to_string())
        );
        // 4000000000 octal = -536870912 decimal -> FFE0000000 hex
        assert_eq!(
            eval("OCT2HEX(\"4000000000\")"),
            CellValue::String("FFE0000000".to_string())
        );
    }

    #[test]
    fn delta_equal() {
        assert_approx(eval("DELTA(5,5)"), 1.0, 0.01);
    }

    #[test]
    fn delta_not_equal() {
        assert_approx(eval("DELTA(5,4)"), 0.0, 0.01);
    }

    #[test]
    fn delta_default() {
        assert_approx(eval("DELTA(0)"), 1.0, 0.01);
    }

    #[test]
    fn delta_distinct_close_values() {
        // Values that differ by more than f64::EPSILON but are distinct
        // should NOT be considered equal (old code used epsilon comparison).
        // 1.0 and 1.0 + 1e-15 are distinct f64 values.
        let a = 1.0_f64;
        let b = 1.0_f64 + 1e-15;
        assert_ne!(a, b);
        assert_approx(eval("DELTA(1, 1+1E-15)"), 0.0, 0.01);
    }

    #[test]
    fn gestep_above() {
        assert_approx(eval("GESTEP(5,4)"), 1.0, 0.01);
    }

    #[test]
    fn gestep_below() {
        assert_approx(eval("GESTEP(3,4)"), 0.0, 0.01);
    }

    #[test]
    fn gestep_equal() {
        assert_approx(eval("GESTEP(4,4)"), 1.0, 0.01);
    }

    #[test]
    fn erf_basic() {
        assert_approx(eval("ERF(1)"), 0.8427007929497149, 1e-9);
    }

    #[test]
    fn erf_range() {
        assert_approx(eval("ERF(0,1)"), 0.8427007929497149, 1e-9);
    }

    #[test]
    fn erfc_basic() {
        assert_approx(eval("ERFC(1)"), 0.1572992070502851, 1e-9);
    }

    #[test]
    fn complex_basic() {
        assert_eq!(eval("COMPLEX(3,4)"), CellValue::String("3+4i".to_string()));
    }

    #[test]
    fn complex_real_only() {
        assert_eq!(eval("COMPLEX(3,0)"), CellValue::String("3".to_string()));
    }

    #[test]
    fn complex_imag_only() {
        assert_eq!(eval("COMPLEX(0,4)"), CellValue::String("4i".to_string()));
    }

    #[test]
    fn complex_negative_imag() {
        assert_eq!(eval("COMPLEX(3,-4)"), CellValue::String("3-4i".to_string()));
    }

    #[test]
    fn imreal_basic() {
        assert_approx(eval("IMREAL(\"3+4i\")"), 3.0, 0.01);
    }

    #[test]
    fn imaginary_basic() {
        assert_approx(eval("IMAGINARY(\"3+4i\")"), 4.0, 0.01);
    }

    #[test]
    fn imabs_basic() {
        assert_approx(eval("IMABS(\"3+4i\")"), 5.0, 0.01);
    }

    #[test]
    fn imargument_basic() {
        assert_approx(eval("IMARGUMENT(\"3+4i\")"), (4.0_f64).atan2(3.0), 0.001);
    }

    #[test]
    fn imconjugate_basic() {
        assert_eq!(
            eval("IMCONJUGATE(\"3+4i\")"),
            CellValue::String("3-4i".to_string())
        );
    }

    #[test]
    fn imsum_basic() {
        assert_eq!(
            eval("IMSUM(\"3+4i\",\"1-2i\")"),
            CellValue::String("4+2i".to_string())
        );
    }

    #[test]
    fn imsub_basic() {
        assert_eq!(
            eval("IMSUB(\"3+4i\",\"1+2i\")"),
            CellValue::String("2+2i".to_string())
        );
    }

    #[test]
    fn improduct_basic() {
        assert_eq!(
            eval("IMPRODUCT(\"1+2i\",\"3+4i\")"),
            CellValue::String("-5+10i".to_string())
        );
    }

    #[test]
    fn imdiv_basic() {
        let result = eval("IMDIV(\"2+4i\",\"1+1i\")");
        assert_eq!(result, CellValue::String("3+i".to_string()));
    }

    #[test]
    fn impower_basic() {
        let result = eval("IMPOWER(\"2+3i\",2)");
        assert_eq!(result, CellValue::String("-5+12i".to_string()));
    }

    #[test]
    fn imsqrt_basic() {
        let result = eval("IMSQRT(\"4\")");
        assert_eq!(result, CellValue::String("2".to_string()));
    }

    #[test]
    fn convert_length() {
        assert_approx(eval("CONVERT(1,\"in\",\"cm\")"), 2.54, 0.001);
    }

    #[test]
    fn convert_weight() {
        assert_approx(eval("CONVERT(1,\"lbm\",\"kg\")"), 0.453592, 0.001);
    }

    #[test]
    fn convert_temperature() {
        assert_approx(eval("CONVERT(100,\"C\",\"F\")"), 212.0, 0.1);
    }

    #[test]
    fn convert_temperature_k() {
        assert_approx(eval("CONVERT(0,\"C\",\"K\")"), 273.15, 0.01);
    }

    #[test]
    fn convert_incompatible() {
        assert_eq!(
            eval("CONVERT(1,\"in\",\"kg\")"),
            CellValue::Error("#N/A".to_string())
        );
    }

    #[test]
    fn besselj_basic() {
        assert_approx(eval("BESSELJ(1.9,2)"), 0.3295, 0.01);
    }

    #[test]
    fn besseli_basic() {
        assert_approx(eval("BESSELI(1.5,1)"), 0.9817, 0.01);
    }

    #[test]
    fn besselj_order_zero() {
        // BESSELJ(0, 0) = 1.0
        assert_approx(eval("BESSELJ(0,0)"), 1.0, 0.01);
    }

    #[test]
    fn besselk_zero_x() {
        assert_eq!(eval("BESSELK(0,1)"), CellValue::Error("#NUM!".to_string()));
    }

    #[test]
    fn besselk_integer_order() {
        // BESSELK(1.5, 1) should be finite (~0.2774)
        let result = eval("BESSELK(1.5,1)");
        if let CellValue::Number(v) = result {
            assert!(v.is_finite(), "BESSELK(1.5,1) should be finite, got {v}");
            assert!((v - 0.2774).abs() < 0.05);
        } else {
            panic!("expected number, got {result:?}");
        }
    }

    #[test]
    fn bessely_zero_x() {
        assert_eq!(eval("BESSELY(0,1)"), CellValue::Error("#NUM!".to_string()));
    }

    #[test]
    fn bessely_integer_order() {
        // BESSELY(2.5, 1) should be finite (~0.1459)
        let result = eval("BESSELY(2.5,1)");
        if let CellValue::Number(v) = result {
            assert!(v.is_finite(), "BESSELY(2.5,1) should be finite, got {v}");
            assert!((v - 0.1459).abs() < 0.05);
        } else {
            panic!("expected number, got {result:?}");
        }
    }

    #[test]
    fn bessely_order_zero() {
        // BESSELY(1, 0) should be finite (~0.0883)
        let result = eval("BESSELY(1,0)");
        if let CellValue::Number(v) = result {
            assert!(v.is_finite(), "BESSELY(1,0) should be finite, got {v}");
            assert!((v - 0.0883).abs() < 0.05);
        } else {
            panic!("expected number, got {result:?}");
        }
    }

    #[test]
    fn bessel_large_x_reference_vectors() {
        // High-precision reference values computed from the DLMF definitions.
        assert_approx(eval("BESSELJ(20,0)"), 0.167_024_664_340_583_16, 1e-12);
        assert_approx(eval("BESSELJ(20,3)"), -0.098_901_394_560_449_58, 1e-12);
        assert_approx(eval("BESSELY(20,0)"), 0.062_640_596_809_383_83, 1e-12);
        assert_approx(eval("BESSELY(20,3)"), 0.149_673_262_713_394_08, 1e-12);
        assert_approx(eval("BESSELI(20,0)"), 43_558_282.559_553_534, 1e-6);
        assert_approx(eval("BESSELI(20,3)"), 34_592_416.340_919_62, 1e-6);
        assert_approx(eval("BESSELK(20,0)"), 5.741_237_815_336_524e-10, 1e-20);
        assert_approx(eval("BESSELK(20,3)"), 7.148_966_692_015_484e-10, 1e-20);
        assert_approx(eval("BESSELJ(20,10)"), 0.186_482_558_023_945_1, 1e-9);
        assert_approx(eval("BESSELY(20,10)"), -0.043_894_653_515_658_4, 1e-12);
        assert_approx(eval("BESSELI(20,10)"), 3_540_200.209_019_521, 1e-6);
        assert_approx(eval("BESSELK(20,10)"), 6.316_214_528_321_58e-9, 1e-19);
    }

    #[test]
    fn bessel_large_x_boundary_regression() {
        assert_approx(eval("BESSELJ(15,2)"), 0.041_571_677_975_250_48, 1e-9);
        assert_approx(eval("BESSELJ(16,2)"), 0.186_198_720_941_292_8, 1e-10);
    }

    #[test]
    fn bessel_validates_domains_and_non_finite_results() {
        assert_eq!(eval("BESSELJ(1,-1)"), CellValue::Error("#NUM!".to_string()));
        assert_eq!(eval("BESSELY(-1,0)"), CellValue::Error("#NUM!".to_string()));
        assert_eq!(
            eval("BESSELI(1000,0)"),
            CellValue::Error("#NUM!".to_string())
        );
    }
}
