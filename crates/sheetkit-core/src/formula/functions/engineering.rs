//! Engineering formula functions: base conversion (BIN2DEC, BIN2HEX, etc.),
//! complex numbers (COMPLEX, IMREAL, IMAGINARY, etc.), DELTA, GESTEP,
//! ERF, ERFC, CONVERT, and Bessel functions.

use crate::cell::CellValue;
use crate::error::Result;
use crate::formula::ast::Expr;
use crate::formula::eval::{coerce_to_number, coerce_to_string, Evaluator};
use crate::formula::functions::conversion::{checked_trunc_i32_in, checked_trunc_i64};
use crate::formula::functions::{check_arg_count, finite_number_or_num_error, FlatArgs};

/// BIN2DEC(number)
pub fn fn_bin2dec(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("BIN2DEC", args, 1, 1)?;
    let s = coerce_to_string(&ctx.eval_expr(&args[0])?);
    let s = s.trim();
    if s.len() > 10 || s.is_empty() || s.chars().any(|c| c != '0' && c != '1') {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let val = i64::from_str_radix(s, 2).unwrap_or(0);
    let result = if s.len() == 10 && s.starts_with('1') {
        val - 1024
    } else {
        val
    };
    Ok(CellValue::Number(result as f64))
}

/// BIN2HEX(number, \[places\])
pub fn fn_bin2hex(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("BIN2HEX", args, 1, 2)?;
    let s = coerce_to_string(&ctx.eval_expr(&args[0])?);
    let s = s.trim();
    if s.len() > 10 || s.is_empty() || s.chars().any(|c| c != '0' && c != '1') {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let val = i64::from_str_radix(s, 2).unwrap_or(0);
    let result = if s.len() == 10 && s.starts_with('1') {
        val - 1024
    } else {
        val
    };
    format_hex(result, args, ctx, 1)
}

/// BIN2OCT(number, \[places\])
pub fn fn_bin2oct(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("BIN2OCT", args, 1, 2)?;
    let s = coerce_to_string(&ctx.eval_expr(&args[0])?);
    let s = s.trim();
    if s.len() > 10 || s.is_empty() || s.chars().any(|c| c != '0' && c != '1') {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let val = i64::from_str_radix(s, 2).unwrap_or(0);
    let result = if s.len() == 10 && s.starts_with('1') {
        val - 1024
    } else {
        val
    };
    format_oct(result, args, ctx, 1)
}

/// DEC2BIN(number, \[places\])
pub fn fn_dec2bin(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("DEC2BIN", args, 1, 2)?;
    let value = coerce_to_number(&ctx.eval_expr(&args[0])?)?;
    let Some(n) = checked_truncated_i64(value, -512, 511) else {
        return Ok(CellValue::Error("#NUM!".to_string()));
    };
    format_bin(n, args, ctx, 1)
}

/// DEC2HEX(number, \[places\])
pub fn fn_dec2hex(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("DEC2HEX", args, 1, 2)?;
    let value = coerce_to_number(&ctx.eval_expr(&args[0])?)?;
    let Some(n) = checked_truncated_i64(value, -549_755_813_888, 549_755_813_887) else {
        return Ok(CellValue::Error("#NUM!".to_string()));
    };
    format_hex(n, args, ctx, 1)
}

/// DEC2OCT(number, \[places\])
pub fn fn_dec2oct(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("DEC2OCT", args, 1, 2)?;
    let value = coerce_to_number(&ctx.eval_expr(&args[0])?)?;
    let Some(n) = checked_truncated_i64(value, -536_870_912, 536_870_911) else {
        return Ok(CellValue::Error("#NUM!".to_string()));
    };
    format_oct(n, args, ctx, 1)
}

/// HEX2BIN(number, \[places\])
pub fn fn_hex2bin(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("HEX2BIN", args, 1, 2)?;
    let s = coerce_to_string(&ctx.eval_expr(&args[0])?);
    let s = s.trim();
    if s.len() > 10 || s.is_empty() || !s.chars().all(|c| c.is_ascii_hexdigit()) {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let val = i64::from_str_radix(s, 16).unwrap_or(0);
    let result = if val > 0x7FFFFFFFFF {
        val - 0x10000000000_i64
    } else {
        val
    };
    if !(-512..=511).contains(&result) {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    format_bin(result, args, ctx, 1)
}

/// HEX2DEC(number)
pub fn fn_hex2dec(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("HEX2DEC", args, 1, 1)?;
    let s = coerce_to_string(&ctx.eval_expr(&args[0])?);
    let s = s.trim();
    if s.len() > 10 || s.is_empty() || !s.chars().all(|c| c.is_ascii_hexdigit()) {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let val = i64::from_str_radix(s, 16).unwrap_or(0);
    let result = if val > 0x7FFFFFFFFF {
        val - 0x10000000000_i64
    } else {
        val
    };
    Ok(CellValue::Number(result as f64))
}

/// HEX2OCT(number, \[places\])
pub fn fn_hex2oct(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("HEX2OCT", args, 1, 2)?;
    let s = coerce_to_string(&ctx.eval_expr(&args[0])?);
    let s = s.trim();
    if s.len() > 10 || s.is_empty() || !s.chars().all(|c| c.is_ascii_hexdigit()) {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let val = i64::from_str_radix(s, 16).unwrap_or(0);
    let result = if val > 0x7FFFFFFFFF {
        val - 0x10000000000_i64
    } else {
        val
    };
    if !(-536_870_912..=536_870_911).contains(&result) {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    format_oct(result, args, ctx, 1)
}

/// OCT2BIN(number, \[places\])
pub fn fn_oct2bin(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("OCT2BIN", args, 1, 2)?;
    let s = coerce_to_string(&ctx.eval_expr(&args[0])?);
    let s = s.trim();
    if s.len() > 10 || s.is_empty() || s.chars().any(|c| !('0'..='7').contains(&c)) {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let val = i64::from_str_radix(s, 8).unwrap_or(0);
    // 30-bit two's complement: values above 2^29-1 are negative.
    let result = if val > 0x1FFFFFFF {
        val - 0x40000000
    } else {
        val
    };
    if !(-512..=511).contains(&result) {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    format_bin(result, args, ctx, 1)
}

/// OCT2DEC(number)
pub fn fn_oct2dec(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("OCT2DEC", args, 1, 1)?;
    let s = coerce_to_string(&ctx.eval_expr(&args[0])?);
    let s = s.trim();
    if s.len() > 10 || s.is_empty() || s.chars().any(|c| !('0'..='7').contains(&c)) {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let val = i64::from_str_radix(s, 8).unwrap_or(0);
    // 30-bit two's complement: values above 2^29-1 are negative.
    let result = if val > 0x1FFFFFFF {
        val - 0x40000000
    } else {
        val
    };
    Ok(CellValue::Number(result as f64))
}

/// OCT2HEX(number, \[places\])
pub fn fn_oct2hex(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("OCT2HEX", args, 1, 2)?;
    let s = coerce_to_string(&ctx.eval_expr(&args[0])?);
    let s = s.trim();
    if s.len() > 10 || s.is_empty() || s.chars().any(|c| !('0'..='7').contains(&c)) {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let val = i64::from_str_radix(s, 8).unwrap_or(0);
    // 30-bit two's complement: values above 2^29-1 are negative.
    let result = if val > 0x1FFFFFFF {
        val - 0x40000000
    } else {
        val
    };
    format_hex(result, args, ctx, 1)
}

/// DELTA(number1, \[number2\])
pub fn fn_delta(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("DELTA", args, 1, 2)?;
    let n1 = coerce_to_number(&ctx.eval_expr(&args[0])?)?;
    let n2 = if args.len() > 1 {
        coerce_to_number(&ctx.eval_expr(&args[1])?)?
    } else {
        0.0
    };
    // Excel DELTA uses exact bitwise equality, not epsilon comparison.
    Ok(CellValue::Number(if n1 == n2 { 1.0 } else { 0.0 }))
}

/// GESTEP(number, \[step\])
pub fn fn_gestep(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("GESTEP", args, 1, 2)?;
    let n = coerce_to_number(&ctx.eval_expr(&args[0])?)?;
    let step = if args.len() > 1 {
        coerce_to_number(&ctx.eval_expr(&args[1])?)?
    } else {
        0.0
    };
    Ok(CellValue::Number(if n >= step { 1.0 } else { 0.0 }))
}

/// ERF(lower_limit, \[upper_limit\])
pub fn fn_erf(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ERF", args, 1, 2)?;
    let lower = coerce_to_number(&ctx.eval_expr(&args[0])?)?;
    if args.len() > 1 {
        let upper = coerce_to_number(&ctx.eval_expr(&args[1])?)?;
        Ok(CellValue::Number(erf(upper) - erf(lower)))
    } else {
        Ok(CellValue::Number(erf(lower)))
    }
}

/// ERFC(x)
pub fn fn_erfc(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ERFC", args, 1, 1)?;
    let x = coerce_to_number(&ctx.eval_expr(&args[0])?)?;
    Ok(CellValue::Number(erfc(x)))
}

/// COMPLEX(real_num, i_num, \[suffix\])
pub fn fn_complex(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("COMPLEX", args, 2, 3)?;
    let real = coerce_to_number(&ctx.eval_expr(&args[0])?)?;
    let imag = coerce_to_number(&ctx.eval_expr(&args[1])?)?;
    let suffix = if args.len() > 2 {
        let s = coerce_to_string(&ctx.eval_expr(&args[2])?);
        if s != "i" && s != "j" {
            return Ok(CellValue::Error("#VALUE!".to_string()));
        }
        s
    } else {
        "i".to_string()
    };
    Ok(CellValue::String(format_complex(real, imag, &suffix)))
}

/// IMREAL(inumber)
pub fn fn_imreal(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("IMREAL", args, 1, 1)?;
    let s = coerce_to_string(&ctx.eval_expr(&args[0])?);
    match parse_complex(&s) {
        Some((real, _)) => Ok(CellValue::Number(real)),
        None => Ok(CellValue::Error("#NUM!".to_string())),
    }
}

/// IMAGINARY(inumber)
pub fn fn_imaginary(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("IMAGINARY", args, 1, 1)?;
    let s = coerce_to_string(&ctx.eval_expr(&args[0])?);
    match parse_complex(&s) {
        Some((_, imag)) => Ok(CellValue::Number(imag)),
        None => Ok(CellValue::Error("#NUM!".to_string())),
    }
}

/// IMABS(inumber)
pub fn fn_imabs(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("IMABS", args, 1, 1)?;
    let s = coerce_to_string(&ctx.eval_expr(&args[0])?);
    match parse_complex(&s) {
        Some((r, i)) => Ok(CellValue::Number((r * r + i * i).sqrt())),
        None => Ok(CellValue::Error("#NUM!".to_string())),
    }
}

/// IMARGUMENT(inumber)
pub fn fn_imargument(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("IMARGUMENT", args, 1, 1)?;
    let s = coerce_to_string(&ctx.eval_expr(&args[0])?);
    match parse_complex(&s) {
        Some((r, i)) => {
            if r == 0.0 && i == 0.0 {
                return Ok(CellValue::Error("#DIV/0!".to_string()));
            }
            Ok(CellValue::Number(complex_argument(r, i)))
        }
        None => Ok(CellValue::Error("#NUM!".to_string())),
    }
}

/// IMCONJUGATE(inumber)
pub fn fn_imconjugate(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("IMCONJUGATE", args, 1, 1)?;
    let s = coerce_to_string(&ctx.eval_expr(&args[0])?);
    match parse_complex(&s) {
        Some((r, i)) => Ok(CellValue::String(format_complex(r, -i, "i"))),
        None => Ok(CellValue::Error("#NUM!".to_string())),
    }
}

/// IMSUM(inumber1, \[inumber2\], ...); a blank cell counts as 0.
pub fn fn_imsum(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("IMSUM", args, 1, 255)?;
    let mut real_sum = 0.0;
    let mut imag_sum = 0.0;
    let values = FlatArgs::read(args, ctx)?;
    for v in values.values() {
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

/// IMSUB(inumber1, inumber2)
pub fn fn_imsub(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("IMSUB", args, 2, 2)?;
    let s1 = coerce_to_string(&ctx.eval_expr(&args[0])?);
    let s2 = coerce_to_string(&ctx.eval_expr(&args[1])?);
    match (parse_complex(&s1), parse_complex(&s2)) {
        (Some((r1, i1)), Some((r2, i2))) => {
            Ok(CellValue::String(format_complex(r1 - r2, i1 - i2, "i")))
        }
        _ => Ok(CellValue::Error("#NUM!".to_string())),
    }
}

/// IMPRODUCT(inumber1, \[inumber2\], ...); a blank cell counts as 0, so
/// the product of valid numbers with a blank among them is 0.
pub fn fn_improduct(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("IMPRODUCT", args, 1, 255)?;
    let values = FlatArgs::read(args, ctx)?;
    let mut real = 1.0;
    let mut imag = 0.0;
    for v in values.values() {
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
    if values.holds_empty() {
        return Ok(CellValue::String(format_complex(0.0, 0.0, "i")));
    }
    Ok(CellValue::String(format_complex(real, imag, "i")))
}

/// IMDIV(inumber1, inumber2)
pub fn fn_imdiv(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("IMDIV", args, 2, 2)?;
    let s1 = coerce_to_string(&ctx.eval_expr(&args[0])?);
    let s2 = coerce_to_string(&ctx.eval_expr(&args[1])?);
    match (parse_complex(&s1), parse_complex(&s2)) {
        (Some((r1, i1)), Some((r2, i2))) => {
            let denom = r2 * r2 + i2 * i2;
            if denom == 0.0 {
                return Ok(CellValue::Error("#NUM!".to_string()));
            }
            let real = (r1 * r2 + i1 * i2) / denom;
            let imag = (i1 * r2 - r1 * i2) / denom;
            Ok(CellValue::String(format_complex(real, imag, "i")))
        }
        _ => Ok(CellValue::Error("#NUM!".to_string())),
    }
}

/// IMPOWER(inumber, number)
pub fn fn_impower(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("IMPOWER", args, 2, 2)?;
    let s = coerce_to_string(&ctx.eval_expr(&args[0])?);
    let n = coerce_to_number(&ctx.eval_expr(&args[1])?)?;
    match parse_complex(&s) {
        Some((r, i)) => {
            let modulus = (r * r + i * i).sqrt();
            if modulus == 0.0 {
                if n > 0.0 {
                    return Ok(CellValue::String("0".to_string()));
                }
                return Ok(CellValue::Error("#NUM!".to_string()));
            }
            let arg = complex_argument(r, i);
            let new_mod = modulus.powf(n);
            let new_arg = arg * n;
            let real = new_mod * new_arg.cos();
            let imag = new_mod * new_arg.sin();
            Ok(CellValue::String(format_complex(real, imag, "i")))
        }
        None => Ok(CellValue::Error("#NUM!".to_string())),
    }
}

/// IMSQRT(inumber)
pub fn fn_imsqrt(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("IMSQRT", args, 1, 1)?;
    let s = coerce_to_string(&ctx.eval_expr(&args[0])?);
    match parse_complex(&s) {
        Some((r, i)) => {
            let modulus = (r * r + i * i).sqrt();
            let arg = complex_argument(r, i);
            let new_mod = modulus.sqrt();
            let new_arg = arg / 2.0;
            let real = new_mod * new_arg.cos();
            let imag = new_mod * new_arg.sin();
            Ok(CellValue::String(format_complex(real, imag, "i")))
        }
        None => Ok(CellValue::Error("#NUM!".to_string())),
    }
}

/// CONVERT(number, from_unit, to_unit)
pub fn fn_convert(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("CONVERT", args, 3, 3)?;
    let n = coerce_to_number(&ctx.eval_expr(&args[0])?)?;
    let from = coerce_to_string(&ctx.eval_expr(&args[1])?);
    let to = coerce_to_string(&ctx.eval_expr(&args[2])?);
    match convert_units(n, &from, &to) {
        Some(result) => Ok(CellValue::Number(result)),
        None => Ok(CellValue::Error("#N/A".to_string())),
    }
}

/// BESSELI(x, n)
pub fn fn_besseli(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("BESSELI", args, 2, 2)?;
    let x = coerce_to_number(&ctx.eval_expr(&args[0])?)?;
    let order = coerce_to_number(&ctx.eval_expr(&args[1])?)?;
    let Some(n) = checked_nonnegative_i32(order) else {
        return Ok(CellValue::Error("#NUM!".to_string()));
    };
    if !x.is_finite() {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    finite_number_or_num_error(bessel_i(x, f64::from(n)))
}

/// BESSELJ(x, n)
pub fn fn_besselj(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("BESSELJ", args, 2, 2)?;
    let x = coerce_to_number(&ctx.eval_expr(&args[0])?)?;
    let order = coerce_to_number(&ctx.eval_expr(&args[1])?)?;
    let Some(n) = checked_nonnegative_i32(order) else {
        return Ok(CellValue::Error("#NUM!".to_string()));
    };
    if !x.is_finite() {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    finite_number_or_num_error(bessel_j(x, f64::from(n)))
}

/// BESSELK(x, n)
pub fn fn_besselk(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("BESSELK", args, 2, 2)?;
    let x = coerce_to_number(&ctx.eval_expr(&args[0])?)?;
    let order = coerce_to_number(&ctx.eval_expr(&args[1])?)?;
    let Some(n) = checked_nonnegative_i32(order) else {
        return Ok(CellValue::Error("#NUM!".to_string()));
    };
    if !x.is_finite() || x <= 0.0 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    if x > 15.0 {
        ctx.charge_evaluation_work(u64::try_from(n.saturating_sub(1).max(0)).unwrap_or(u64::MAX))?;
    }
    finite_number_or_num_error(bessel_k(x, n))
}

/// BESSELY(x, n)
pub fn fn_bessely(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("BESSELY", args, 2, 2)?;
    let x = coerce_to_number(&ctx.eval_expr(&args[0])?)?;
    let order = coerce_to_number(&ctx.eval_expr(&args[1])?)?;
    let Some(n) = checked_nonnegative_i32(order) else {
        return Ok(CellValue::Error("#NUM!".to_string()));
    };
    if !x.is_finite() || x <= 0.0 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    if x > 15.0 {
        ctx.charge_evaluation_work(u64::try_from(n.saturating_sub(1).max(0)).unwrap_or(u64::MAX))?;
    }
    finite_number_or_num_error(bessel_y(x, n))
}

const MAX_ENGINEERING_PLACES: f64 = 10.0;

#[derive(Clone, Copy)]
enum EngineeringPlaces {
    Omitted,
    Width(usize),
    Invalid,
}

fn checked_truncated_i64(value: f64, min: i64, max: i64) -> Option<i64> {
    checked_trunc_i64(value, min, max)
}

fn checked_nonnegative_i32(value: f64) -> Option<i32> {
    checked_trunc_i32_in(value, 0, i32::MAX)
}

fn engineering_places(
    args: &[Expr],
    ctx: &mut Evaluator,
    places_idx: usize,
) -> Result<EngineeringPlaces> {
    if args.len() <= places_idx {
        return Ok(EngineeringPlaces::Omitted);
    }
    let places = coerce_to_number(&ctx.eval_expr(&args[places_idx])?)?;
    if !places.is_finite() {
        return Ok(EngineeringPlaces::Invalid);
    }
    let truncated = places.trunc();
    if !(1.0..=MAX_ENGINEERING_PLACES).contains(&truncated) {
        return Ok(EngineeringPlaces::Invalid);
    }
    Ok(EngineeringPlaces::Width(truncated as usize))
}

fn format_bin(n: i64, args: &[Expr], ctx: &mut Evaluator, places_idx: usize) -> Result<CellValue> {
    let places = engineering_places(args, ctx, places_idx)?;
    if matches!(places, EngineeringPlaces::Invalid) {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let s = if n >= 0 {
        format!("{n:b}")
    } else {
        let bits = (n as u64) & 0x3FF;
        format!("{bits:010b}")
    };
    if let EngineeringPlaces::Width(width) = places {
        if n >= 0 && s.len() > width {
            return Ok(CellValue::Error("#NUM!".to_string()));
        }
        if n >= 0 {
            ctx.check_output_bytes(u64::try_from(width).unwrap_or(u64::MAX))?;
            return Ok(CellValue::String(format!("{s:0>width$}")));
        }
    }
    ctx.check_output_bytes(u64::try_from(s.len()).unwrap_or(u64::MAX))?;
    Ok(CellValue::String(s))
}

fn format_hex(n: i64, args: &[Expr], ctx: &mut Evaluator, places_idx: usize) -> Result<CellValue> {
    let places = engineering_places(args, ctx, places_idx)?;
    if matches!(places, EngineeringPlaces::Invalid) {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let s = if n >= 0 {
        format!("{n:X}")
    } else {
        let bits = (n as u64) & 0xFF_FFFF_FFFF;
        format!("{bits:010X}")
    };
    if let EngineeringPlaces::Width(width) = places {
        if n >= 0 && s.len() > width {
            return Ok(CellValue::Error("#NUM!".to_string()));
        }
        if n >= 0 {
            ctx.check_output_bytes(u64::try_from(width).unwrap_or(u64::MAX))?;
            return Ok(CellValue::String(format!("{s:0>width$}")));
        }
    }
    ctx.check_output_bytes(u64::try_from(s.len()).unwrap_or(u64::MAX))?;
    Ok(CellValue::String(s))
}

fn format_oct(n: i64, args: &[Expr], ctx: &mut Evaluator, places_idx: usize) -> Result<CellValue> {
    let places = engineering_places(args, ctx, places_idx)?;
    if matches!(places, EngineeringPlaces::Invalid) {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let s = if n >= 0 {
        format!("{n:o}")
    } else {
        // 10 octal digits = 30 bits
        let bits = (n as u64) & 0x3FFFFFFF;
        format!("{bits:010o}")
    };
    if let EngineeringPlaces::Width(width) = places {
        if n >= 0 && s.len() > width {
            return Ok(CellValue::Error("#NUM!".to_string()));
        }
        if n >= 0 {
            ctx.check_output_bytes(u64::try_from(width).unwrap_or(u64::MAX))?;
            return Ok(CellValue::String(format!("{s:0>width$}")));
        }
    }
    ctx.check_output_bytes(u64::try_from(s.len()).unwrap_or(u64::MAX))?;
    Ok(CellValue::String(s))
}

/// Magnitude from which the continued fraction replaces the power series.
const ERF_TAIL_START: f64 = 2.0;

/// Error function, accurate to about 1e-15.
fn erf(x: f64) -> f64 {
    if x.abs() < ERF_TAIL_START {
        erf_series(x)
    } else {
        (1.0 - erfc_tail(x.abs())).copysign(x)
    }
}

/// Complementary error function; keeps its relative accuracy for large `x`,
/// where `1 - erf(x)` would lose every digit.
fn erfc(x: f64) -> f64 {
    if x.abs() < ERF_TAIL_START {
        1.0 - erf_series(x)
    } else if x < 0.0 {
        2.0 - erfc_tail(-x)
    } else {
        erfc_tail(x)
    }
}

/// Power series of erf for small `|x|` (Abramowitz and Stegun 7.1.6). Its
/// terms all have the sign of `x`, so nothing cancels.
fn erf_series(x: f64) -> f64 {
    let mut term = x;
    let mut sum = x;
    // 60 terms reach full precision at |x| = 2.
    for n in 1_i32..=60 {
        term *= 2.0 * x * x / f64::from(2 * n + 1);
        sum += term;
    }
    std::f64::consts::FRAC_2_SQRT_PI * (-x * x).exp() * sum
}

/// Continued fraction of erfc for `x >= 2` (Abramowitz and Stegun 7.1.14),
/// evaluated from the innermost level outward.
fn erfc_tail(x: f64) -> f64 {
    // 60 levels reach full precision at x = 2; larger x converge faster.
    let denominator = (1_i32..=60)
        .rev()
        .fold(x, |inner, level| x + f64::from(level) / 2.0 / inner);
    std::f64::consts::FRAC_2_SQRT_PI / 2.0 * (-x * x).exp() / denominator
}

pub(super) fn parse_complex(s: &str) -> Option<(f64, f64)> {
    let s = s.trim();
    if s.is_empty() {
        return None;
    }
    if let Ok(n) = s.parse::<f64>() {
        return Some((n, 0.0));
    }
    if s == "i" || s == "j" {
        return Some((0.0, 1.0));
    }
    if s == "-i" || s == "-j" {
        return Some((0.0, -1.0));
    }
    if s == "+i" || s == "+j" {
        return Some((0.0, 1.0));
    }
    let suffix = if s.ends_with('i') || s.ends_with('j') {
        s.len() - 1
    } else {
        return None;
    };
    let body = &s[..suffix];
    let sign_pos = body.rfind('+').or_else(|| {
        let rp = body.rfind('-')?;
        if rp == 0 {
            None
        } else {
            Some(rp)
        }
    });
    match sign_pos {
        Some(pos) => {
            let real_str = &body[..pos];
            let imag_str = &body[pos..];
            let real = if real_str.is_empty() {
                0.0
            } else {
                real_str.parse::<f64>().ok()?
            };
            let imag = if imag_str == "+" || imag_str.is_empty() {
                1.0
            } else if imag_str == "-" {
                -1.0
            } else {
                imag_str.parse::<f64>().ok()?
            };
            Some((real, imag))
        }
        None => {
            let imag = if body == "+" || body.is_empty() {
                1.0
            } else if body == "-" {
                -1.0
            } else {
                body.parse::<f64>().ok()?
            };
            Some((0.0, imag))
        }
    }
}

pub(super) fn format_complex(real: f64, imag: f64, suffix: &str) -> String {
    let real = clean_float(real);
    let imag = clean_float(imag);
    if imag == 0.0 {
        return format_number(real);
    }
    if real == 0.0 {
        if imag == 1.0 {
            return suffix.to_string();
        }
        if imag == -1.0 {
            return format!("-{suffix}");
        }
        return format!("{}{suffix}", format_number(imag));
    }
    let imag_str = if imag == 1.0 {
        format!("+{suffix}")
    } else if imag == -1.0 {
        format!("-{suffix}")
    } else if imag > 0.0 {
        format!("+{}{suffix}", format_number(imag))
    } else {
        format!("{}{suffix}", format_number(imag))
    };
    format!("{}{imag_str}", format_number(real))
}

/// The angle of `real + imag i` in radians. An imaginary part of -0, as in
/// "-1-0i", counts as 0 and gives pi for a negative real number, not -pi.
fn complex_argument(real: f64, imag: f64) -> f64 {
    (imag + 0.0).atan2(real)
}

fn clean_float(v: f64) -> f64 {
    if v.abs() < 1e-15 {
        0.0
    } else {
        v
    }
}

fn format_number(n: f64) -> String {
    if n.fract() == 0.0 && n.is_finite() && n.abs() < 1e15 {
        format!("{}", n as i64)
    } else {
        format!("{n}")
    }
}

fn convert_units(value: f64, from: &str, to: &str) -> Option<f64> {
    let from_base = unit_to_base_factor(from)?;
    let to_base = unit_to_base_factor(to)?;
    if from_base.1 != to_base.1 {
        if from_base.1 == "C" && to_base.1 == "C" {
            return None;
        }
        return None;
    }
    if from_base.1 == "C" {
        let celsius = temp_to_celsius(value, from)?;
        return celsius_to_temp(celsius, to);
    }
    Some(value * from_base.0 / to_base.0)
}

fn temp_to_celsius(value: f64, unit: &str) -> Option<f64> {
    match unit {
        "C" | "cel" => Some(value),
        "F" | "fah" => Some((value - 32.0) * 5.0 / 9.0),
        "K" | "kel" => Some(value - 273.15),
        "Rank" => Some((value - 491.67) * 5.0 / 9.0),
        "Reau" => Some(value * 5.0 / 4.0),
        _ => None,
    }
}

fn celsius_to_temp(celsius: f64, unit: &str) -> Option<f64> {
    match unit {
        "C" | "cel" => Some(celsius),
        "F" | "fah" => Some(celsius * 9.0 / 5.0 + 32.0),
        "K" | "kel" => Some(celsius + 273.15),
        "Rank" => Some((celsius + 273.15) * 9.0 / 5.0),
        "Reau" => Some(celsius * 4.0 / 5.0),
        _ => None,
    }
}

fn unit_to_base_factor(unit: &str) -> Option<(f64, &'static str)> {
    match unit {
        // Weight/Mass (base: kg)
        "g" => Some((0.001, "mass")),
        "kg" => Some((1.0, "mass")),
        "mg" => Some((1e-6, "mass")),
        "lbm" => Some((0.45359237, "mass")),
        "ozm" => Some((0.028349523125, "mass")),
        "stone" => Some((6.35029318, "mass")),
        "ton" => Some((907.18474, "mass")),
        "sg" => Some((14.593903, "mass")),
        "u" => Some((1.66053906660e-27, "mass")),
        "grain" => Some((6.479891e-5, "mass")),
        "cwt" | "shweight" => Some((45.359237, "mass")),
        "uk_cwt" | "lcwt" | "hweight" => Some((50.80234544, "mass")),
        "LTON" | "brton" => Some((1016.0469088, "mass")),

        // Distance (base: m)
        "m" => Some((1.0, "dist")),
        "km" => Some((1000.0, "dist")),
        "cm" => Some((0.01, "dist")),
        "mm" => Some((0.001, "dist")),
        "mi" => Some((1609.344, "dist")),
        "Nmi" => Some((1852.0, "dist")),
        "in" => Some((0.0254, "dist")),
        "ft" => Some((0.3048, "dist")),
        "yd" => Some((0.9144, "dist")),
        "ang" => Some((1e-10, "dist")),
        "ell" => Some((1.143, "dist")),
        "ly" => Some((9.46073047258e15, "dist")),
        "parsec" | "pc" => Some((3.08567758149e16, "dist")),
        "Pica" | "Picapt" => Some((0.00035277778, "dist")),
        "pica" => Some((0.00423333333, "dist")),
        "survey_mi" => Some((1609.3472, "dist")),

        // Time (base: s)
        "sec" | "s" => Some((1.0, "time")),
        "min" | "mn" => Some((60.0, "time")),
        "hr" => Some((3600.0, "time")),
        "day" | "d" => Some((86400.0, "time")),
        "yr" => Some((365.25 * 86400.0, "time")),

        // Speed (base: m/s)
        "m/s" | "m/sec" => Some((1.0, "speed")),
        "m/h" | "m/hr" => Some((1.0 / 3600.0, "speed")),
        "mph" => Some((0.44704, "speed")),
        "kn" | "admkn" => Some((0.514444444, "speed")),

        // Area (base: m^2)
        "ar" => Some((100.0, "area")),
        "ha" => Some((10000.0, "area")),
        "uk_acre" => Some((4046.8564224, "area")),
        "us_acre" => Some((4046.8726, "area")),

        // Volume (base: l)
        "l" | "L" | "lt" => Some((1.0, "vol")),
        "ml" => Some((0.001, "vol")),
        "gal" => Some((3.78541178, "vol")),
        "qt" => Some((0.946352946, "vol")),
        "pt" | "us_pt" => Some((0.473176473, "vol")),
        "cup" => Some((0.236588236, "vol")),
        "oz" | "fl_oz" | "us_oz" => Some((0.0295735296, "vol")),
        "tbs" => Some((0.0147867648, "vol")),
        "tsp" => Some((0.00492892159, "vol")),
        "uk_gal" => Some((4.54609, "vol")),
        "uk_qt" => Some((1.1365225, "vol")),
        "uk_pt" => Some((0.56826125, "vol")),

        // Energy (base: J)
        "J" | "j" => Some((1.0, "energy")),
        "e" => Some((1e-7, "energy")),
        "cal" => Some((4.1868, "energy")),
        "eV" | "ev" => Some((1.602176634e-19, "energy")),
        "HPh" | "hh" => Some((2684519.5, "energy")),
        "Wh" | "wh" => Some((3600.0, "energy")),
        "flb" => Some((1.3558179483, "energy")),
        "BTU" | "btu" => Some((1055.05585262, "energy")),

        // Power (base: W)
        "W" | "w" => Some((1.0, "power")),
        "kW" | "kw" => Some((1000.0, "power")),
        "HP" | "h" => Some((745.69987158, "power")),
        "PS" => Some((735.49875, "power")),

        // Force (base: N)
        "N" => Some((1.0, "force")),
        "dyn" | "dy" => Some((1e-5, "force")),
        "lbf" => Some((4.4482216152605, "force")),
        "pond" => Some((9.80665e-3, "force")),

        // Pressure (base: Pa)
        "Pa" | "p" => Some((1.0, "press")),
        "atm" | "at" => Some((101325.0, "press")),
        "mmHg" => Some((133.322, "press")),
        "psi" => Some((6894.757, "press")),
        "Torr" => Some((133.3224, "press")),

        // Temperature (special handling)
        "C" | "cel" | "F" | "fah" | "K" | "kel" | "Rank" | "Reau" => Some((1.0, "C")),

        // Information (base: bit)
        "bit" => Some((1.0, "info")),
        "byte" => Some((8.0, "info")),

        _ => None,
    }
}

fn bessel_y(x: f64, n: i32) -> f64 {
    if x > 15.0 {
        let y0 = bessel_jy_asymptotic(x, 0).1;
        if n == 0 {
            return y0;
        }
        let mut previous = y0;
        let mut current = bessel_jy_asymptotic(x, 1).1;
        for order in 1..n {
            (previous, current) = (current, 2.0 * order as f64 / x * current - previous);
        }
        return current;
    }
    // For integer orders, the generic formula divides by sin(n*pi) = 0.
    // Use the limiting form via numerical differentiation instead.
    let nf = n as f64;
    let eps = 1e-8;
    let y_plus = {
        let v = nf + eps;
        let pi = std::f64::consts::PI;
        ((v * pi).cos() * bessel_j(x, v) - bessel_j(x, -v)) / (v * pi).sin()
    };
    let y_minus = {
        let v = nf - eps;
        let pi = std::f64::consts::PI;
        ((v * pi).cos() * bessel_j(x, v) - bessel_j(x, -v)) / (v * pi).sin()
    };
    (y_plus + y_minus) / 2.0
}

/// Evaluate J_v(x) for real (non-integer) order v using the power series.
fn bessel_j(x: f64, v: f64) -> f64 {
    if x.abs() > 15.0 && v.fract() == 0.0 && v * v <= 2.0 * x.abs() {
        let n = v as i32;
        let value = bessel_jy_asymptotic(x.abs(), n).0;
        return if x < 0.0 && n % 2 != 0 { -value } else { value };
    }
    let mut sum = 0.0;
    for m in 0_i32..50 {
        let sign = if m % 2 == 0 { 1.0 } else { -1.0 };
        let numer = (x / 2.0).powf(2.0 * m as f64 + v);
        let denom = gamma(m as f64 + 1.0) * gamma(m as f64 + v + 1.0);
        if denom == 0.0 || !numer.is_finite() {
            break;
        }
        sum += sign * numer / denom;
    }
    sum
}

fn bessel_k(x: f64, n: i32) -> f64 {
    if x > 15.0 {
        let k0 = bessel_ik_asymptotic(x, 0).1;
        if n == 0 {
            return k0;
        }
        let mut previous = k0;
        let mut current = bessel_ik_asymptotic(x, 1).1;
        for order in 1..n {
            (previous, current) = (current, previous + 2.0 * order as f64 / x * current);
        }
        return current;
    }
    // For integer orders, the generic formula divides by sin(n*pi) = 0.
    // Use the limiting form via numerical differentiation.
    let nf = n as f64;
    let eps = 1e-8;
    let pi = std::f64::consts::PI;
    let k_plus = {
        let v = nf + eps;
        pi / 2.0 * (bessel_i(x, -v) - bessel_i(x, v)) / (v * pi).sin()
    };
    let k_minus = {
        let v = nf - eps;
        pi / 2.0 * (bessel_i(x, -v) - bessel_i(x, v)) / (v * pi).sin()
    };
    (k_plus + k_minus) / 2.0
}

/// Evaluate I_v(x) for real (non-integer) order v using the power series.
fn bessel_i(x: f64, v: f64) -> f64 {
    if x.abs() > 15.0 && v.fract() == 0.0 && v * v <= 2.0 * x.abs() {
        let n = v as i32;
        let value = bessel_ik_asymptotic(x.abs(), n).0;
        return if x < 0.0 && n % 2 != 0 { -value } else { value };
    }
    let mut sum = 0.0;
    for m in 0_i32..50 {
        let numer = (x / 2.0).powf(2.0 * m as f64 + v);
        let denom = gamma(m as f64 + 1.0) * gamma(m as f64 + v + 1.0);
        if denom == 0.0 || !numer.is_finite() {
            break;
        }
        sum += numer / denom;
    }
    sum
}

fn bessel_jy_asymptotic(x: f64, n: i32) -> (f64, f64) {
    let mu = 4.0 * (n as f64).powi(2);
    let mut term = 1.0;
    let mut p = 1.0;
    let mut q = 0.0;
    let mut previous = f64::INFINITY;
    for k in 1..=40 {
        let odd = (2 * k - 1) as f64;
        term *= (mu - odd * odd) / (k as f64 * 8.0 * x);
        if term.abs() > previous {
            break;
        }
        previous = term.abs();
        if k % 2 == 0 {
            p += if k % 4 == 0 { term } else { -term };
        } else {
            q += if k % 4 == 1 { term } else { -term };
        }
    }
    let phase = x - n as f64 * std::f64::consts::FRAC_PI_2 - std::f64::consts::FRAC_PI_4;
    let scale = (2.0 / (std::f64::consts::PI * x)).sqrt();
    let (sin, cos) = phase.sin_cos();
    (scale * (cos * p - sin * q), scale * (sin * p + cos * q))
}

fn bessel_ik_asymptotic(x: f64, n: i32) -> (f64, f64) {
    let mu = 4.0 * (n as f64).powi(2);
    let mut term = 1.0;
    let mut i_sum = 1.0;
    let mut k_sum = 1.0;
    let mut previous = f64::INFINITY;
    for k in 1..=40 {
        let odd = (2 * k - 1) as f64;
        term *= (mu - odd * odd) / (k as f64 * 8.0 * x);
        if term.abs() > previous {
            break;
        }
        previous = term.abs();
        k_sum += term;
        i_sum += if k % 2 == 0 { term } else { -term };
    }
    (
        x.exp() / (2.0 * std::f64::consts::PI * x).sqrt() * i_sum,
        (std::f64::consts::PI / (2.0 * x)).sqrt() * (-x).exp() * k_sum,
    )
}

/// Lanczos approximation of the Gamma function for real arguments.
fn gamma(z: f64) -> f64 {
    if z < 0.5 {
        let pi = std::f64::consts::PI;
        return pi / ((pi * z).sin() * gamma(1.0 - z));
    }
    let g = 7.0;
    let c = [
        0.999_999_999_999_809_9,
        676.520_368_121_885_1,
        -1_259.139_216_722_402_8,
        771.323_428_777_653_1,
        -176.615_029_162_140_6,
        12.507_343_278_686_905,
        -0.138_571_095_265_720_12,
        9.984_369_578_019_572e-6,
        1.505_632_735_149_311_6e-7,
    ];
    let z = z - 1.0;
    let mut x = c[0];
    for (i, &coeff) in c.iter().enumerate().skip(1) {
        x += coeff / (z + i as f64);
    }
    let t = z + g + 0.5;
    (2.0 * std::f64::consts::PI).sqrt() * t.powf(z + 0.5) * (-t).exp() * x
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
        assert_approx(eval("DELTA(1, 1.000000000000001)"), 0.0, 0.01);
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
        if let CellValue::String(s) = &result {
            let parsed = super::parse_complex(s).unwrap();
            assert!((parsed.0 - (-5.0)).abs() < 0.01);
            assert!((parsed.1 - 12.0).abs() < 0.01);
        } else {
            panic!("expected string, got {result:?}");
        }
    }

    #[test]
    fn imsqrt_basic() {
        let result = eval("IMSQRT(\"4\")");
        if let CellValue::String(s) = &result {
            let parsed = super::parse_complex(s).unwrap();
            assert!((parsed.0 - 2.0).abs() < 0.01);
            assert!(parsed.1.abs() < 0.01);
        } else {
            panic!("expected string, got {result:?}");
        }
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
