//! Complex numbers as text: `3+4i` and `3+4j`, for the functions COMPLEX and IM*.

use crate::cell::CellValue;
use crate::date_serial::DateSystem;
use crate::error::{Error, Result};
use crate::formula::ast::Expr;
use crate::formula::eval::{coerce_to_string, Evaluator};
use crate::formula::functions::conversion::text_number;
use crate::formula::functions::{error_code, finished_text, is_text};

/// The cell error `code` in place of a value.
pub(super) fn error<T>(code: &str) -> Result<T> {
    Err(Error::FormulaError(code.to_string()))
}

/// `value`, or 0 when it is below the smallest normal number.
pub(super) fn flushed(value: f64) -> f64 {
    if value.is_subnormal() {
        0.0
    } else {
        value
    }
}

/// Significant digits of the parts of a complex number in text.
const DIGITS: usize = 15;
/// Most characters, sign excluded, of a part that is written without an
/// exponent: one more than in other text.
const MAX_PLAIN_LEN: usize = 21;

/// A complex number.
#[derive(Clone, Copy)]
pub(super) struct Complex {
    pub(super) re: f64,
    pub(super) im: f64,
}

/// Reads a complex number and the letter of its imaginary unit, `None` for a number
/// alone: `3+4i`, `-j`, or `5`. `None` for other text.
///
/// The parts are what VALUE reads, such as `5%` and `1,000`. A sign may
/// follow the one between them.
fn parse(text: &str, system: DateSystem) -> Option<(Complex, Option<char>)> {
    let text = text.trim_matches(' ');
    let (body, unit) = match text.strip_suffix(['i', 'j']) {
        Some(body) => (body, text.chars().next_back()),
        None => (text, None),
    };
    let mut before = ' ';
    let split = body.char_indices().find_map(|(index, c)| {
        let is_operator = index > 0 && matches!(c, '+' | '-') && !matches!(before, 'E' | 'e');
        before = c;
        is_operator.then_some(index)
    });
    if unit.is_none() {
        let re = match split {
            Some(_) => return None,
            None => part(body, system)?,
        };
        return Some((Complex { re, im: 0.0 }, None));
    }
    let (re, im) = body.split_at(split.unwrap_or(0));
    let re = match split {
        Some(_) => part(re, system)?,
        None => 0.0,
    };
    let im = match im {
        "" | "+" => 1.0,
        "-" => -1.0,
        im => part(im, system)?,
    };
    Some((Complex { re, im }, unit))
}

/// The number that `text` spells after an optional sign, with its digits after
/// the 15th ignored. `None` for one that Excel does not read: from 1E308 on, or
/// below 1E-309 and not 0.
fn part(text: &str, system: DateSystem) -> Option<f64> {
    let (sign, text) = match text.strip_prefix('-') {
        Some(size) => (-1.0, size),
        None => (1.0, text.strip_prefix('+').unwrap_or(text)),
    };
    let mut digits = 0;
    let mut is_exponent = false;
    let text: String = text
        .chars()
        .map(|c| {
            is_exponent |= matches!(c, 'E' | 'e');
            if is_exponent || !c.is_ascii_digit() {
                return c;
            }
            digits += usize::from(digits > 0 || c != '0');
            if digits > DIGITS {
                '0'
            } else {
                c
            }
        })
        .collect();
    let number = text_number(&text, system)?;
    let is_read = match number.abs() {
        0.0 => digits == 0,
        size => (1e-309..1e308).contains(&size),
    };
    is_read.then_some(sign * number)
}

/// The text of one part of a complex number with 15 significant digits, or
/// `None` when it is no number that a cell can hold.
fn part_text(value: f64) -> Option<String> {
    let value = flushed(value);
    if value == 0.0 {
        return Some("0".to_string());
    }
    let rounded = format!("{value:.*e}", DIGITS - 1);
    if !rounded.parse::<f64>().ok()?.is_finite() {
        return None;
    }
    let (mantissa, exponent) = rounded.split_once('e')?;
    let exponent: i32 = exponent.parse().ok()?;
    let sign = if value < 0.0 { "-" } else { "" };
    let mantissa = mantissa.trim_start_matches('-');
    let mantissa = mantissa.trim_end_matches('0').trim_end_matches('.');
    let digits = mantissa.replace('.', "");
    let zeros = exponent.unsigned_abs() as usize;
    if exponent < 0 && 1 + zeros + digits.len() <= MAX_PLAIN_LEN {
        return Some(format!("{sign}0.{}{digits}", "0".repeat(zeros - 1)));
    }
    if exponent >= 0 && zeros < MAX_PLAIN_LEN {
        let digits = format!("{digits:0<width$}", width = zeros + 1);
        let (whole, fraction) = digits.split_at(zeros + 1);
        let point = if fraction.is_empty() { "" } else { "." };
        return Some(format!("{sign}{whole}{point}{fraction}"));
    }
    let exponent_sign = if exponent < 0 { '-' } else { '+' };
    Some(format!("{sign}{mantissa}E{exponent_sign}{zeros:02}"))
}

/// The text of `number` with the imaginary unit `unit`, or `None` when a part
/// is no number that a cell can hold. A part of 0 is left out.
pub(super) fn text_of(number: Complex, unit: char) -> Option<String> {
    let re = part_text(number.re)?;
    let mut im = part_text(number.im)?;
    if im == "0" {
        return Some(re);
    }
    // Excel writes 1i for a number that only rounds to 1.
    if number.im.abs() == 1.0 {
        im.pop();
    }
    if re == "0" {
        return Some(format!("{im}{unit}"));
    }
    let plus = if im.starts_with('-') { "" } else { "+" };
    Some(format!("{re}{plus}{im}{unit}"))
}

/// From this angle on Excel calculates no sine, cosine, or tangent.
const ANGLE_LIMIT: f64 = 134_217_728.0;
/// `angle`, or NaN when it is beyond [`ANGLE_LIMIT`].
pub(super) fn limited(angle: f64) -> f64 {
    if angle.abs() < ANGLE_LIMIT {
        angle
    } else {
        f64::NAN
    }
}

/// The complex number with the parts `re * size` and `im * size`, which are 0
/// for a `size` of 0 also when `re` or `im` is not known.
pub(super) fn scaled(re: f64, im: f64, size: f64) -> Complex {
    if size == 0.0 {
        return Complex { re: 0.0, im: 0.0 };
    }
    Complex {
        re: re * size,
        im: im * size,
    }
}

/// The complex number that `value` is, and the letter of its imaginary unit when
/// it has one. #NUM! for text that is no complex number and #VALUE! for a logical
/// value.
pub(super) fn complex(value: &CellValue, ctx: &Evaluator) -> Result<(Complex, Option<char>)> {
    if let Some(code) = error_code(value) {
        return error(code);
    }
    if is_text(value) {
        return match parse(&coerce_to_string(value), ctx.date_system()) {
            Some(parsed) => Ok(parsed),
            None => error("#NUM!"),
        };
    }
    if matches!(value, CellValue::Bool(_)) {
        return error("#VALUE!");
    }
    let re = flushed(ctx.number(value)?);
    Ok((Complex { re, im: 0.0 }, None))
}

/// [`complex`] for the argument `arg`; #N/A for an omitted one.
pub(super) fn argument(arg: &Expr, ctx: &mut Evaluator) -> Result<(Complex, Option<char>)> {
    if matches!(arg, Expr::Missing) {
        return error("#N/A");
    }
    let value = ctx.eval_expr(arg)?;
    complex(&value, ctx)
}

/// The letter of the imaginary unit of a result from numbers with the units
/// `first` and `second`. The cell error `code` when they differ.
pub(super) fn common_unit(
    first: Option<char>,
    second: Option<char>,
    code: &str,
) -> Result<Option<char>> {
    match (first, second) {
        (Some(first), Some(second)) if first != second => error(code),
        _ => Ok(first.or(second)),
    }
}

/// The text of the result `number` with the imaginary unit `unit`, which is i when no
/// argument has one. #NUM! when a part is no number that a cell can hold.
pub(super) fn finished(number: Complex, unit: Option<char>, ctx: &Evaluator) -> Result<CellValue> {
    match text_of(number, unit.unwrap_or('i')) {
        Some(text) => finished_text(ctx, text),
        None => error("#NUM!"),
    }
}
