//! Decimal rounding and text at Excel's 15 significant digits.
//!
//! An `f64` such as `1.005` is stored slightly off its decimal value. The
//! helpers here first take the 15-digit decimal that Excel shows for a value
//! and then round that decimal, so binary noise never decides a result.

use std::fmt::{self, Write};

/// Significant decimal digits kept by Excel.
const SIGNIFICANT_DIGITS: i32 = 15;
/// Every `f64` at or above this magnitude is an integer.
const INTEGRAL_MAGNITUDE: f64 = 4_503_599_627_370_496.0;
/// Fraction digits in scientific notation that write any `f64` exactly.
const EXACT_FRACTION_DIGITS: usize = 766;
/// Bytes of the longest text in scientific notation: sign, leading digit,
/// point, exact fraction, and an exponent such as `e-324`.
const EXACT_TEXT_LEN: usize = EXACT_FRACTION_DIGITS + 8;
/// Bytes that hold a `u64` followed by `e` and a negated `i32`.
const SCALED_TEXT_LEN: usize = 32;
/// Bits of an `f64` mantissa after the leading one.
const FRACTION_BITS: i32 = 52;
/// Smallest integer with 16 decimal digits.
const MANTISSA_LIMIT: u64 = 10_u64.pow(SIGNIFICANT_DIGITS as u32);
/// Largest `n` for which a 53-bit integer times `5^n` fits in a `u128`.
const MAX_SCALE_UP: i32 = 32;
/// Largest `n` for which every `f64` with `15 + n` integer digits fits in a
/// `u128`.
const MAX_SCALE_DOWN: i32 = 23;

/// Powers of five up to [`MAX_SCALE_UP`].
const POW5: [u128; MAX_SCALE_UP as usize + 1] = {
    let mut powers = [1; MAX_SCALE_UP as usize + 1];
    let mut n = 1;
    while n < powers.len() {
        powers[n] = powers[n - 1] * 5;
        n += 1;
    }
    powers
};
/// Powers of ten up to `10^15`.
const POW10: [u64; SIGNIFICANT_DIGITS as usize + 1] = {
    let mut powers = [1; SIGNIFICANT_DIGITS as usize + 1];
    let mut n = 1;
    while n < powers.len() {
        powers[n] = powers[n - 1] * 10;
        n += 1;
    }
    powers
};
/// Every power of ten that an `f64` holds exactly.
const EXACT_POW10: [f64; 23] = [
    1e0, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11, 1e12, 1e13, 1e14, 1e15, 1e16,
    1e17, 1e18, 1e19, 1e20, 1e21, 1e22,
];

/// Text formatted into a fixed buffer instead of the heap. Writing more than
/// `N` bytes is a formatting error.
struct StackText<const N: usize> {
    bytes: [u8; N],
    len: usize,
}

impl<const N: usize> StackText<N> {
    /// Format `args`. Returns `None` when the text does not fit.
    fn new(args: fmt::Arguments<'_>) -> Option<Self> {
        let mut text = Self {
            bytes: [0; N],
            len: 0,
        };
        text.write_fmt(args).ok()?;
        Some(text)
    }

    /// The formatted text.
    fn as_str(&self) -> Option<&str> {
        std::str::from_utf8(self.bytes.get(..self.len)?).ok()
    }
}

impl<const N: usize> Write for StackText<N> {
    fn write_str(&mut self, text: &str) -> fmt::Result {
        let end = self.len + text.len();
        let target = self.bytes.get_mut(self.len..end).ok_or(fmt::Error)?;
        target.copy_from_slice(text.as_bytes());
        self.len = end;
        Ok(())
    }
}

/// How the digits beyond the rounding position affect the result.
#[derive(Clone, Copy)]
enum Direction {
    /// Nearest, with halves away from zero.
    Nearest,
    /// Away from zero.
    Up,
    /// Toward zero.
    Down,
}

impl Direction {
    /// Round `value` to an integer.
    fn apply(self, value: f64) -> f64 {
        match self {
            Self::Nearest => value.round(),
            Self::Up if value >= 0.0 => value.ceil(),
            Self::Up => value.floor(),
            Self::Down => value.trunc(),
        }
    }
}

/// Magnitude of a finite number rounded half away from zero to 15 significant
/// digits: `mantissa * 10^(exponent - 14)`.
struct Decimal15 {
    /// Zero, or exactly 15 decimal digits.
    mantissa: u64,
    /// Power of ten of the leading digit.
    exponent: i32,
}

impl Decimal15 {
    /// Decompose `|value|`. Returns `None` for NaN and infinities.
    fn new(value: f64) -> Option<Self> {
        if !value.is_finite() {
            return None;
        }
        if value == 0.0 {
            return Some(Self {
                mantissa: 0,
                exponent: 0,
            });
        }
        Self::from_integers(value).or_else(|| Self::from_text(value))
    }

    /// Decompose a finite nonzero value in exact integer arithmetic. Returns
    /// `None` when an intermediate could exceed 128 bits, which leaves about
    /// 1e-18 to 1e38 to this path.
    fn from_integers(value: f64) -> Option<Self> {
        let bits = value.to_bits();
        let log2 = ((bits >> FRACTION_BITS) & 0x7FF) as i32 - 1023;
        // |value| = significand * 2^shift. Subnormals, which have no implied
        // leading one, are far below the supported range.
        let significand = (bits & ((1 << FRACTION_BITS) - 1)) | (1 << FRACTION_BITS);
        let shift = log2 - FRACTION_BITS;
        // floor(log2 * log10(2)): the decimal exponent, or one less.
        let estimate = (log2 * 78_913) >> 18;
        let (mut mantissa, mut round_up) = scaled_floor(significand, shift, 14 - estimate)?;
        let mut exponent = estimate;
        if mantissa >= MANTISSA_LIMIT {
            exponent += 1;
            (mantissa, round_up) = scaled_floor(significand, shift, 14 - exponent)?;
        }
        Some(Self::rounded(mantissa, exponent, round_up))
    }

    /// Decompose a finite value of any magnitude through its decimal text.
    fn from_text(value: f64) -> Option<Self> {
        // 17 digits decide the rounding unless the two extra ones are "50";
        // only then can the value be on either side of an exact half.
        let text = StackText::<SCALED_TEXT_LEN>::new(format_args!("{:.16e}", value.abs()))?;
        let (digits, exponent) = text.as_str()?.split_once('e')?;
        let exponent: i32 = exponent.parse().ok()?;
        let digits = digits
            .bytes()
            .filter(u8::is_ascii_digit)
            .fold(0_u64, |acc, digit| acc * 10 + u64::from(digit - b'0'));
        let round_up = match digits % 100 {
            50 => StackText::<EXACT_TEXT_LEN>::new(format_args!(
                "{:.EXACT_FRACTION_DIGITS$e}",
                value.abs()
            ))?
            .as_str()?
            .bytes()
            .filter(u8::is_ascii_digit)
            .nth(SIGNIFICANT_DIGITS as usize)
            .is_some_and(|digit| digit >= b'5'),
            extra => extra > 50,
        };
        Some(Self::rounded(digits / 100, exponent, round_up))
    }

    /// Apply the rounding decision to a 15-digit `mantissa`, renormalizing
    /// when it carries into a 16th digit.
    fn rounded(mantissa: u64, exponent: i32, round_up: bool) -> Self {
        let mantissa = mantissa + u64::from(round_up);
        if mantissa == MANTISSA_LIMIT {
            Self {
                mantissa: mantissa / 10,
                exponent: exponent + 1,
            }
        } else {
            Self { mantissa, exponent }
        }
    }

    /// Number of mantissa digits to the right of the `digits`-th decimal
    /// place; negative when that place lies beyond the mantissa.
    fn digits_below(&self, digits: i64) -> i64 {
        i64::from(SIGNIFICANT_DIGITS - 1 - self.exponent).saturating_sub(digits)
    }

    /// The value in units of `10^-digits`, rounded to an integer. Returns
    /// `None` when the mantissa does not reach that decimal place.
    fn round_to(&self, digits: i64, direction: Direction) -> Option<u64> {
        let dropped = self.digits_below(digits);
        if dropped < 0 {
            return None;
        }
        let (kept, half_or_more, inexact) = if dropped > i64::from(SIGNIFICANT_DIGITS) {
            (0, false, self.mantissa != 0)
        } else {
            let unit = POW10[dropped as usize];
            let rest = self.mantissa % unit;
            (self.mantissa / unit, rest * 2 >= unit, rest != 0)
        };
        let round_up = match direction {
            Direction::Nearest => half_or_more,
            Direction::Up => inexact,
            Direction::Down => false,
        };
        Some(kept + u64::from(round_up))
    }
}

/// Integer part of `significand * 2^shift * 10^scale`, and whether the rest is
/// at least one half. Both are exact.
///
/// `significand` has 53 bits, and `scale` must bring the product to at least
/// 1e14 and below 1e16. Returns `None` when `scale` is outside
/// `-MAX_SCALE_DOWN..=MAX_SCALE_UP`.
fn scaled_floor(significand: u64, shift: i32, scale: i32) -> Option<(u64, bool)> {
    let significand = u128::from(significand);
    if (0..=MAX_SCALE_UP).contains(&scale) {
        // 10^scale = 5^scale * 2^scale.
        let product = significand * POW5[scale as usize];
        let shift = shift + scale;
        if shift >= 0 {
            return Some(((product << shift) as u64, false));
        }
        let half_and_rest = product >> (-shift - 1);
        return Some(((half_and_rest >> 1) as u64, half_and_rest & 1 == 1));
    }
    if !(-MAX_SCALE_DOWN..0).contains(&scale) {
        return None;
    }
    let divisor = POW5[-scale as usize] << -scale;
    let (dividend, divisor) = if shift >= 0 {
        (significand << shift, divisor)
    } else {
        (significand, divisor << -shift)
    };
    let quotient = dividend / divisor;
    let rest = dividend - quotient * divisor;
    Some((quotient as u64, rest * 2 >= divisor))
}

/// The `f64` nearest to `units * 10^exponent` when one operation on exact
/// operands gives it; `units` is at most `10^15`.
///
/// Both operands are exact, so the single IEEE operation is correctly rounded
/// and gives the same bits as parsing the decimal text.
fn exact_scale(units: u64, exponent: i64) -> Option<f64> {
    let power = *EXACT_POW10.get(usize::try_from(exponent.unsigned_abs()).ok()?)?;
    let units = units as f64;
    Some(if exponent < 0 {
        units / power
    } else {
        units * power
    })
}

/// `value` snapped to 15 significant decimal digits (what Excel stores for
/// display). NaN and infinities are returned unchanged, and so is a value
/// whose snapped form would exceed the `f64` range.
pub(crate) fn snap15(value: f64) -> f64 {
    let already_exact = value.fract() == 0.0 && value.abs() < 1e15;
    if already_exact || !value.is_finite() {
        return value;
    }
    let exact = Decimal15::new(value).and_then(|decimal| {
        let exponent = decimal.exponent - (SIGNIFICANT_DIGITS - 1);
        exact_scale(decimal.mantissa, i64::from(exponent))
    });
    if let Some(magnitude) = exact {
        return magnitude.copysign(value);
    }
    match general_text(value).parse::<f64>() {
        Ok(snapped) if snapped.is_finite() => snapped,
        _ => value,
    }
}

/// Round `value` at `digits` decimal places in the given direction.
fn round_at(value: f64, digits: i32, direction: Direction) -> f64 {
    let Some(decimal) = Decimal15::new(value) else {
        return value;
    };
    match decimal.round_to(i64::from(digits), direction) {
        Some(0) => 0.0,
        Some(units) => {
            let exponent = -i64::from(digits);
            exact_scale(units, exponent)
                .or_else(|| {
                    StackText::<SCALED_TEXT_LEN>::new(format_args!("{units}e{exponent}"))?
                        .as_str()?
                        .parse()
                        .ok()
                })
                .map_or(value, |magnitude| magnitude.copysign(value))
        }
        None => round_beyond_15_digits(value, digits, direction),
    }
}

/// Round at a decimal place finer than the 15th significant digit, where
/// snapping would discard digits that the `f64` still holds.
fn round_beyond_15_digits(value: f64, digits: i32, direction: Direction) -> f64 {
    // Always a positive power of ten: 10^-n is not exact in binary.
    let factor = 10_f64.powi(digits.saturating_abs());
    let unscale = |units: f64| {
        if digits > 0 {
            units / factor
        } else {
            units * factor
        }
    };
    let scaled = if digits > 0 {
        value * factor
    } else {
        value / factor
    };
    if !scaled.is_finite() || scaled.abs() >= INTEGRAL_MAGNITUDE {
        return value;
    }
    // A value that already has this many decimals must not move by one unit
    // because its scaled form is inexact.
    if unscale(scaled.round()) == value {
        return value;
    }
    unscale(direction.apply(scaled))
}

/// Rounds half away from zero at `digits` decimal places after snapping the
/// scaled value to 15 significant digits.
///
/// Negative `digits` round to the left of the decimal point. NaN and
/// infinities are returned unchanged; a result beyond the `f64` range is an
/// infinity.
pub(crate) fn round_half_away(value: f64, digits: i32) -> f64 {
    round_at(value, digits, Direction::Nearest)
}

/// Rounds toward zero at `digits` decimal places; otherwise like
/// [`round_half_away`].
pub(crate) fn round_toward_zero(value: f64, digits: i32) -> f64 {
    round_at(value, digits, Direction::Down)
}

/// Rounds away from zero at `digits` decimal places; otherwise like
/// [`round_half_away`].
pub(crate) fn round_away_from_zero(value: f64, digits: i32) -> f64 {
    round_at(value, digits, Direction::Up)
}

/// Shortest decimal text with at most 15 significant digits.
///
/// Scientific (`1E+20`, `1E-10`) when the absolute value is at least 1e15 or
/// below 1e-9 and not zero. NaN and infinities, which no cell can hold, give
/// Rust's `NaN`, `inf`, and `-inf`.
pub(crate) fn general_text(value: f64) -> String {
    let Some(decimal) = Decimal15::new(value) else {
        return value.to_string();
    };
    if decimal.mantissa == 0 {
        return "0".to_string();
    }
    let sign = if value < 0.0 { "-" } else { "" };
    let exponent = decimal.exponent;
    if (-9..SIGNIFICANT_DIGITS).contains(&exponent) {
        let decimals = (SIGNIFICANT_DIGITS - 1 - exponent).unsigned_abs() as usize;
        let (integer, fraction) = fixed_digits(value, decimals);
        return join_decimal(sign, &integer, &fraction);
    }
    let digits = decimal.mantissa.to_string();
    let (first, rest) = digits.split_at(1);
    let exponent_sign = if exponent < 0 { '-' } else { '+' };
    format!(
        "{}E{exponent_sign}{}",
        join_decimal(sign, first, rest),
        exponent.unsigned_abs()
    )
}

/// Join the parts of a decimal number, leaving out trailing fraction zeros.
fn join_decimal(sign: &str, integer: &str, fraction: &str) -> String {
    let fraction = fraction.trim_end_matches('0');
    let point = if fraction.is_empty() { "" } else { "." };
    format!("{sign}{integer}{point}{fraction}")
}

/// Decimal digits of `|value|` rounded half away from zero to `decimals`
/// places, with no integer saturation: returns (integer digits, fraction
/// digits).
///
/// The integer part has no leading zeros except a single `0`; the fraction
/// has exactly `decimals` digits, so the caller bounds `decimals`. Digits
/// after the 15th significant one are zeros. NaN and infinities have no
/// digits and give two empty strings.
pub(crate) fn fixed_digits(value: f64, decimals: usize) -> (String, String) {
    let Some(decimal) = Decimal15::new(value) else {
        return (String::new(), String::new());
    };
    let places = i64::try_from(decimals).unwrap_or(i64::MAX);
    let mut digits = match decimal.round_to(places, Direction::Nearest) {
        Some(units) => units.to_string(),
        None if decimal.mantissa == 0 => "0".to_string(),
        None => {
            let missing = decimal.digits_below(places).unsigned_abs() as usize;
            format!("{}{}", decimal.mantissa, "0".repeat(missing))
        }
    };
    if digits.len() <= decimals {
        digits.insert_str(0, &"0".repeat(decimals - digits.len() + 1));
    }
    let fraction = digits.split_off(digits.len() - decimals);
    (digits, fraction)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn snap15_removes_binary_noise() {
        assert_eq!(snap15(0.1 + 0.2), 0.3);
        assert_eq!(snap15(1.005 * 100.0), 100.5);
        assert_eq!(snap15(-(0.1 + 0.2)), -0.3);
        assert_eq!(snap15(1.0 / 3.0), 0.333333333333333);
        assert_eq!(snap15(1_234_567_890_123_456.0), 1_234_567_890_123_460.0);
        for value in [0.0, 1.0, -7.25, 999_999_999_999_999.0, 1e15, f64::MAX] {
            assert_eq!(snap15(value), value);
        }
    }

    #[test]
    fn exact_halves_at_the_sixteenth_digit_round_away_from_zero() {
        // The values are exact in binary, so the 16th digit is a true half.
        assert_eq!(snap15(1_234_567_890_123.625), 1_234_567_890_123.63);
        assert_eq!(snap15(-1_234_567_890_123.625), -1_234_567_890_123.63);
        let next_below = 1_234_567_890_123.625 - 2_f64.powi(-12);
        assert_eq!(snap15(next_below), 1_234_567_890_123.62);
        // At or above 1e15 the half comes from a division, not a shift.
        assert_eq!(snap15(1_234_567_890_123_465.0), 1_234_567_890_123_470.0);
        assert_eq!(snap15(1_234_567_890_123_464.0), 1_234_567_890_123_460.0);
    }

    #[test]
    fn integer_and_text_decomposition_agree() {
        let parts = |decimal: Decimal15| (decimal.mantissa, decimal.exponent);
        let mut compared = 0;
        for exponent in -330..=308 {
            for digits in ["1", "9.99999999999999", "9.999999999999995", "1.005", "3.7"] {
                let value: f64 = format!("{digits}e{exponent}").parse().unwrap();
                for value in [value.next_down(), value, value.next_up()] {
                    if value <= 0.0 {
                        continue;
                    }
                    if let Some(decimal) = Decimal15::from_integers(value) {
                        let text = Decimal15::from_text(value).unwrap();
                        assert_eq!(parts(decimal), parts(text), "{value:e}");
                        compared += 1;
                    }
                }
            }
        }
        assert!(compared > 800, "{compared}");
    }

    #[test]
    fn non_finite_values_pass_through() {
        for round in [
            snap15,
            |v| round_half_away(v, 2),
            |v| round_toward_zero(v, -2),
            |v| round_away_from_zero(v, 0),
        ] {
            assert!(round(f64::NAN).is_nan());
            assert_eq!(round(f64::INFINITY), f64::INFINITY);
            assert_eq!(round(f64::NEG_INFINITY), f64::NEG_INFINITY);
        }
        assert_eq!(
            fixed_digits(f64::INFINITY, 2),
            (String::new(), String::new())
        );
    }

    #[test]
    fn rounding_at_negative_digits() {
        assert_eq!(round_half_away(1250.0, -2), 1300.0);
        assert_eq!(round_half_away(-1250.0, -2), -1300.0);
        assert_eq!(round_toward_zero(1299.0, -2), 1200.0);
        assert_eq!(round_away_from_zero(1201.0, -2), 1300.0);
        assert_eq!(round_half_away(49.0, -2), 0.0);
        assert_eq!(round_half_away(50.0, -2), 100.0);
        assert_eq!(round_away_from_zero(1.0, -2), 100.0);
        assert_eq!(round_half_away(9.0, -20), 0.0);
    }

    #[test]
    fn values_with_more_than_fifteen_digits_keep_them() {
        assert_eq!(
            round_half_away(1_234_567_890_123_456.0, 0),
            1_234_567_890_123_456.0
        );
        assert_eq!(
            round_half_away(1_234_567_890_123.456_7, 3),
            1_234_567_890_123.457
        );
        assert_eq!(round_half_away(1e300, -2), 1e300);
        assert_eq!(round_away_from_zero(1.1, 15), 1.1);
        assert_eq!(round_toward_zero(1.1, 300), 1.1);
        assert_eq!(round_half_away(5e-324, 400), 5e-324);
    }

    #[test]
    fn extreme_digit_counts_do_not_panic() {
        for value in [0.0, 5e-324, 1.5, -1e15, f64::MAX] {
            for digits in [i32::MIN, -400, 0, 400, i32::MAX] {
                assert!(!round_half_away(value, digits).is_nan());
                assert!(!round_toward_zero(value, digits).is_nan());
                assert!(!round_away_from_zero(value, digits).is_nan());
            }
        }
    }

    #[test]
    fn general_text_uses_fifteen_digits() {
        for (value, expected) in [
            (0.0, "0"),
            (-0.0, "0"),
            (0.1 + 0.2, "0.3"),
            (1.0 / 3.0, "0.333333333333333"),
            (-2.5, "-2.5"),
            (100.0, "100"),
            (999_999_999_999_999.0, "999999999999999"),
            (999_999_999_999_999.9, "1E+15"),
            (1e15, "1E+15"),
            (1e20, "1E+20"),
            (-1.25e100, "-1.25E+100"),
            (1e-9, "0.000000001"),
            (1e-10, "1E-10"),
            (1.5e-300, "1.5E-300"),
        ] {
            assert_eq!(general_text(value), expected, "{value:e}");
        }
    }

    #[test]
    fn fixed_digits_pads_and_does_not_saturate() {
        for (value, decimals, integer, fraction) in [
            (1.005, 2, "1", "01"),
            (-1.005, 2, "1", "01"),
            (0.0, 3, "0", "000"),
            (0.004, 2, "0", "00"),
            (0.005, 2, "0", "01"),
            (999.995, 2, "1000", "00"),
            (0.5, 0, "1", ""),
            (1e20, 1, "100000000000000000000", "0"),
            (1.0 / 3.0, 17, "0", "33333333333333300"),
            (1e-300, 2, "0", "00"),
        ] {
            let expected = (integer.to_string(), fraction.to_string());
            assert_eq!(fixed_digits(value, decimals), expected, "{value:e}");
        }
    }
}
