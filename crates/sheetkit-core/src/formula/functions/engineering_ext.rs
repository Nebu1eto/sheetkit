//! Bit, error, and complex number functions beyond the basic ones.

use std::f64::consts::{LOG10_E, LOG2_E};

use crate::cell::CellValue;
use crate::error::Result;
use crate::formula::ast::Expr;
use crate::formula::eval::Evaluator;
use crate::formula::functions::check_arg_count;
use crate::formula::functions::complex::{
    argument, error, finished, flushed, limited, scaled, Complex,
};
use crate::formula::functions::engineering::{erf, erfc};
use crate::formula::functions::table::{takes, Builtin, Parameter, Unions};

/// The function `name` of this family, given in uppercase and without a
/// prefix.
pub(super) fn lookup(name: &str) -> Option<Builtin> {
    use Parameter::{NoReference, Value};
    const TOOLPAK_UNIONS: Unions = Unions::Error("#VALUE!");
    Some(match name {
        "BITAND" => takes(fn_bitand, &[Value, Value]),
        "BITLSHIFT" => takes(fn_bitlshift, &[Value, Value]),
        "BITOR" => takes(fn_bitor, &[Value, Value]),
        "BITRSHIFT" => takes(fn_bitrshift, &[Value, Value]),
        "BITXOR" => takes(fn_bitxor, &[Value, Value]),
        "ERF.PRECISE" => takes(fn_erf_precise, &[NoReference]).unions(TOOLPAK_UNIONS),
        "ERFC.PRECISE" => takes(fn_erfc_precise, &[NoReference]).unions(TOOLPAK_UNIONS),
        "IMCOS" => takes(fn_imcos, &[NoReference]).unions(TOOLPAK_UNIONS),
        "IMCOSH" => takes(fn_imcosh, &[NoReference]).unions(TOOLPAK_UNIONS),
        "IMCOT" => takes(fn_imcot, &[NoReference]).unions(TOOLPAK_UNIONS),
        "IMCSC" => takes(fn_imcsc, &[NoReference]).unions(TOOLPAK_UNIONS),
        "IMCSCH" => takes(fn_imcsch, &[NoReference]).unions(TOOLPAK_UNIONS),
        "IMEXP" => takes(fn_imexp, &[NoReference]).unions(TOOLPAK_UNIONS),
        "IMLN" => takes(fn_imln, &[NoReference]).unions(TOOLPAK_UNIONS),
        "IMLOG10" => takes(fn_imlog10, &[NoReference]).unions(TOOLPAK_UNIONS),
        "IMLOG2" => takes(fn_imlog2, &[NoReference]).unions(TOOLPAK_UNIONS),
        "IMSEC" => takes(fn_imsec, &[NoReference]).unions(TOOLPAK_UNIONS),
        "IMSECH" => takes(fn_imsech, &[NoReference]).unions(TOOLPAK_UNIONS),
        "IMSIN" => takes(fn_imsin, &[NoReference]).unions(TOOLPAK_UNIONS),
        "IMSINH" => takes(fn_imsinh, &[NoReference]).unions(TOOLPAK_UNIONS),
        "IMTAN" => takes(fn_imtan, &[NoReference]).unions(TOOLPAK_UNIONS),
        _ => return None,
    })
}

/// The largest number that the bit functions take and give: 2^48 - 1.
const MAX_BITS: f64 = 281_474_976_710_655.0;
/// The most places by which a number is shifted.
const MAX_SHIFT: f64 = 53.0;
/// The most places to the left after which a result is checked. Excel gives 0
/// for more, whatever the number is.
const MAX_CHECKED_SHIFT: f64 = 48.0;

/// `number` as a whole number from 0 to 2^48 - 1; #NUM! for any other.
fn bits(number: f64) -> Result<u64> {
    if number.fract() != 0.0 || !(0.0..=MAX_BITS).contains(&number) {
        return error("#NUM!");
    }
    Ok(number as u64)
}

/// Combines the two numbers of `args` bit by bit.
fn combine(
    name: &str,
    args: &[Expr],
    ctx: &mut Evaluator,
    operation: fn(u64, u64) -> u64,
) -> Result<CellValue> {
    check_arg_count(name, args, 2, 2)?;
    let first = ctx.eval_number(&args[0])?;
    let second = ctx.eval_number(&args[1])?;
    let result = operation(bits(first)?, bits(second)?);
    Ok(CellValue::Number(result as f64))
}

/// BITAND(number1, number2) - the bits set in both numbers
fn fn_bitand(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    combine("BITAND", args, ctx, |a, b| a & b)
}

/// BITOR(number1, number2) - the bits set in at least one number
fn fn_bitor(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    combine("BITOR", args, ctx, |a, b| a | b)
}

/// BITXOR(number1, number2) - the bits set in exactly one number
fn fn_bitxor(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    combine("BITXOR", args, ctx, |a, b| a ^ b)
}

/// `number` shifted by `places`, cut to a whole number: to the left when it is
/// positive and to the right when it is negative. #NUM! for more than 53 places,
/// unless the number is 0, and for a result above 2^48 - 1.
fn shifted(number: f64, places: f64) -> Result<CellValue> {
    let number = bits(number)?;
    let places = places.trunc();
    if number == 0 {
        return Ok(CellValue::Number(0.0));
    }
    if places.abs() > MAX_SHIFT {
        return error("#NUM!");
    }
    if places > MAX_CHECKED_SHIFT {
        return Ok(CellValue::Number(0.0));
    }
    let result = (number as f64 * places.exp2()).floor();
    if result > MAX_BITS {
        return error("#NUM!");
    }
    Ok(CellValue::Number(result))
}

/// BITLSHIFT(number, places) - number shifted to the left, or to the right by
/// negative places
fn fn_bitlshift(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("BITLSHIFT", args, 2, 2)?;
    let number = ctx.eval_number(&args[0])?;
    shifted(number, ctx.eval_number(&args[1])?)
}

/// BITRSHIFT(number, places) - number shifted to the right, or to the left by
/// negative places
fn fn_bitrshift(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("BITRSHIFT", args, 2, 2)?;
    let number = ctx.eval_number(&args[0])?;
    shifted(number, -ctx.eval_number(&args[1])?)
}

/// Applies `compute` to the only argument of `name`, which is no logical value.
fn of_number(
    name: &str,
    args: &[Expr],
    ctx: &mut Evaluator,
    compute: fn(f64) -> f64,
) -> Result<CellValue> {
    check_arg_count(name, args, 1, 1)?;
    let value = ctx.eval_expr(&args[0])?;
    if matches!(value, CellValue::Bool(_)) {
        return error("#VALUE!");
    }
    Ok(CellValue::Number(flushed(compute(ctx.number(&value)?))))
}

/// ERF.PRECISE(x) - error function from 0 to x
fn fn_erf_precise(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_number("ERF.PRECISE", args, ctx, erf)
}

/// ERFC.PRECISE(x) - complementary error function from x on
fn fn_erfc_precise(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_number("ERFC.PRECISE", args, ctx, erfc)
}

/// Applies `compute` to the complex number that is the only argument of
/// `name`. #NUM! for text that is none and for a result that is no number, and
/// #VALUE! for a logical value.
fn of_complex(
    name: &str,
    args: &[Expr],
    ctx: &mut Evaluator,
    compute: fn(Complex) -> Complex,
) -> Result<CellValue> {
    check_arg_count(name, args, 1, 1)?;
    let (number, unit) = argument(&args[0], ctx)?;
    finished(compute(number), unit, ctx)
}

/// From here on e^-2x is nothing besides e^2x.
const STEEP: f64 = 18.4;
/// From here on cosh(2x) may be more than the largest number.
const VERY_STEEP: f64 = 350.0;

/// The real part of `z` for a hyperbolic sine or cosine. For a real number NaN
/// when e^|x| is more than the largest number, as for SINH and COSH.
fn powered(z: Complex) -> f64 {
    if z.im == 0.0 && z.re.abs().exp().is_infinite() {
        f64::NAN
    } else {
        z.re
    }
}

/// The hyperbolic sine and cosine of `x`, both from one exponential function
/// as Excel calculates them for IMSIN and IMCOS. The sine is accurate for a
/// small `x` too.
fn hyperbolic(x: f64) -> (f64, f64) {
    let grown = flushed(x.exp());
    let shrunk = 1.0 / grown;
    let sine = if x.abs() < 1.0 {
        x.sinh()
    } else {
        (grown - shrunk) / 2.0
    };
    (sine, (grown + shrunk) / 2.0)
}

/// sinh(x)^2, for a large `x` calculated as Excel does.
fn sinh_squared(x: f64) -> f64 {
    if x.abs() < 1.0 {
        x.sinh().powi(2)
    } else {
        ((2.0 * x).cosh() - 1.0) / 2.0
    }
}

/// 2 / e^|x|, or 0 when 1 / e^|x| is below the smallest normal number.
fn steep_reciprocal(x: f64) -> f64 {
    2.0 * flushed((-x.abs()).exp())
}

/// Complex sine.
fn sine(z: Complex) -> Complex {
    let (angle, (sinh, cosh)) = (limited(z.re), hyperbolic(limited(z.im)));
    Complex {
        re: angle.sin() * cosh,
        im: angle.cos() * sinh,
    }
}

/// Complex cosine.
fn cosine(z: Complex) -> Complex {
    let (angle, (sinh, cosh)) = (limited(z.re), hyperbolic(limited(z.im)));
    Complex {
        re: angle.cos() * cosh,
        im: -(angle.sin() * sinh),
    }
}

/// Complex tangent, by Kahan's formula, which loses no digits.
fn tangent(z: Complex) -> Complex {
    let angle = limited(z.re);
    if z.im.abs() > STEEP {
        let size = flushed((-2.0 * z.im.abs()).exp());
        return Complex {
            im: 1.0_f64.copysign(z.im),
            ..scaled(4.0 * angle.sin() * angle.cos(), 0.0, size)
        };
    }
    let tan = angle.tan();
    let growth = 1.0 + tan * tan;
    let sinh = z.im.sinh();
    let cosh = (1.0 + sinh * sinh).sqrt();
    let divisor = 1.0 + growth * sinh * sinh;
    Complex {
        re: tan / divisor,
        im: growth * cosh * sinh / divisor,
    }
}

/// Complex cotangent.
fn cotangent(z: Complex) -> Complex {
    let tangent = tangent(z);
    if z.im == 0.0 {
        return Complex {
            re: 1.0 / tangent.re,
            im: 0.0,
        };
    }
    let square = tangent.re * tangent.re + tangent.im * tangent.im;
    Complex {
        re: tangent.re / square,
        im: -tangent.im / square,
    }
}

/// Complex secant.
fn secant(z: Complex) -> Complex {
    let angle = limited(z.re);
    let (sin, cos) = angle.sin_cos();
    if z.im == 0.0 {
        return Complex {
            re: 1.0 / cos,
            im: 0.0,
        };
    }
    if z.im.abs() > VERY_STEEP {
        return scaled(cos, sin * z.im.signum(), steep_reciprocal(z.im));
    }
    let divisor = cos * cos + sinh_squared(z.im);
    Complex {
        re: cos * (z.im.cosh() / divisor),
        im: sin * (z.im.sinh() / divisor),
    }
}

/// Complex cosecant.
fn cosecant(z: Complex) -> Complex {
    let angle = limited(z.re);
    let (sin, cos) = angle.sin_cos();
    if z.im == 0.0 {
        return Complex {
            re: 1.0 / sin,
            im: 0.0,
        };
    }
    if z.im.abs() > VERY_STEEP {
        return scaled(sin, -cos * z.im.signum(), steep_reciprocal(z.im));
    }
    let divisor = sin * sin + sinh_squared(z.im);
    Complex {
        re: sin * (z.im.cosh() / divisor),
        im: -cos * (z.im.sinh() / divisor),
    }
}

/// Complex hyperbolic secant.
fn hyperbolic_secant(z: Complex) -> Complex {
    if z.im == 0.0 {
        return Complex {
            re: 1.0 / z.re.cosh(),
            im: 0.0,
        };
    }
    let (sin, cos) = limited(z.im).sin_cos();
    if z.re.abs() > VERY_STEEP {
        return scaled(cos, -sin * z.re.signum(), steep_reciprocal(z.re));
    }
    let sinh = z.re.sinh();
    let divisor = sinh * sinh + cos * cos;
    Complex {
        re: cos * z.re.cosh() / divisor,
        im: -sin * sinh / divisor,
    }
}

/// Complex hyperbolic cosecant.
fn hyperbolic_cosecant(z: Complex) -> Complex {
    if z.im == 0.0 {
        return Complex {
            re: 1.0 / z.re.sinh(),
            im: 0.0,
        };
    }
    let (sin, cos) = limited(z.im).sin_cos();
    if z.re.abs() > VERY_STEEP {
        return scaled(cos * z.re.signum(), -sin, steep_reciprocal(z.re));
    }
    let sinh = z.re.sinh();
    let divisor = sinh * sinh + sin * sin;
    Complex {
        re: cos * sinh / divisor,
        im: -sin * z.re.cosh() / divisor,
    }
}

/// IMCOS(inumber) - cosine of a complex number
fn fn_imcos(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_complex("IMCOS", args, ctx, cosine)
}

/// IMCOT(inumber) - cotangent of a complex number
fn fn_imcot(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_complex("IMCOT", args, ctx, cotangent)
}

/// IMCSC(inumber) - cosecant of a complex number
fn fn_imcsc(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_complex("IMCSC", args, ctx, cosecant)
}

/// IMCSCH(inumber) - hyperbolic cosecant of a complex number
fn fn_imcsch(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_complex("IMCSCH", args, ctx, hyperbolic_cosecant)
}

/// IMSEC(inumber) - secant of a complex number
fn fn_imsec(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_complex("IMSEC", args, ctx, secant)
}

/// IMSECH(inumber) - hyperbolic secant of a complex number
fn fn_imsech(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_complex("IMSECH", args, ctx, hyperbolic_secant)
}

/// IMSIN(inumber) - sine of a complex number
fn fn_imsin(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_complex("IMSIN", args, ctx, sine)
}

/// IMTAN(inumber) - tangent of a complex number
fn fn_imtan(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_complex("IMTAN", args, ctx, tangent)
}

/// IMSINH(inumber) - hyperbolic sine of a complex number
fn fn_imsinh(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_complex("IMSINH", args, ctx, |z| {
        let (size, angle) = (powered(z), limited(z.im));
        Complex {
            re: size.sinh() * angle.cos(),
            im: size.cosh() * angle.sin(),
        }
    })
}

/// IMCOSH(inumber) - hyperbolic cosine of a complex number
fn fn_imcosh(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_complex("IMCOSH", args, ctx, |z| {
        let (size, angle) = (powered(z), limited(z.im));
        Complex {
            re: size.cosh() * angle.cos(),
            im: size.sinh() * angle.sin(),
        }
    })
}

/// IMEXP(inumber) - e raised to a complex number
fn fn_imexp(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_complex("IMEXP", args, ctx, |z| {
        let angle = limited(z.im);
        // e^x may be too large while both parts of the result are not.
        let (size, rest) = match z.re.exp() {
            f64::INFINITY => ((z.re / 2.0).exp(), (z.re / 2.0).exp()),
            size => (size, 1.0),
        };
        Complex {
            re: size * angle.cos() * rest,
            im: size * angle.sin() * rest,
        }
    })
}

/// The logarithm of `z`: `log` of its size, and its angle multiplied by `scale`,
/// which is the logarithm of e. NaN when the square of the size, for a `z` with
/// two parts, is no normal number.
fn logarithm(z: Complex, log: fn(f64) -> f64, scale: f64) -> Complex {
    let square = z.re * z.re + z.im * z.im;
    let size = if z.re != 0.0 && z.im != 0.0 && !square.is_normal() {
        f64::NAN
    } else {
        z.re.hypot(z.im)
    };
    Complex {
        re: log(size),
        // An imaginary part of -0 counts as 0.
        im: (z.im + 0.0).atan2(z.re) * scale,
    }
}

/// IMLN(inumber) - natural logarithm of a complex number
fn fn_imln(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_complex("IMLN", args, ctx, |z| logarithm(z, f64::ln, 1.0))
}

/// IMLOG10(inumber) - logarithm of a complex number to the base 10
fn fn_imlog10(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    of_complex("IMLOG10", args, ctx, |z| logarithm(z, f64::log10, LOG10_E))
}

/// IMLOG2(inumber) - logarithm of a complex number to the base 2
fn fn_imlog2(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    // The next larger number gives the 15 digits of Excel.
    const SCALE: f64 = LOG2_E * (1.0 + f64::EPSILON);
    of_complex("IMLOG2", args, ctx, |z| {
        logarithm(z, |size| size.ln() * SCALE, SCALE)
    })
}
