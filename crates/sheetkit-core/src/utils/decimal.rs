//! Decimal rounding and text at Excel's 15 significant digits.
//!
//! An `f64` such as `1.005` is stored slightly off its decimal value. The
//! helpers here first take the 15-digit decimal that Excel shows for a value
//! and then round that decimal, so binary noise never decides a result.

/// Significant decimal digits kept by Excel.
const SIGNIFICANT_DIGITS: i32 = 15;
/// Every `f64` at or above this magnitude is an integer.
const INTEGRAL_MAGNITUDE: f64 = 4_503_599_627_370_496.0;
/// Fraction digits in scientific notation that write any `f64` exactly.
const EXACT_FRACTION_DIGITS: usize = 766;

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
        // 17 digits decide the rounding unless the two extra ones are "50";
        // only then can the value be on either side of an exact half.
        let text = format!("{:.16e}", value.abs());
        let (digits, exponent) = text.split_once('e')?;
        let mut exponent: i32 = exponent.parse().ok()?;
        let digits = digits
            .bytes()
            .filter(u8::is_ascii_digit)
            .fold(0_u64, |acc, digit| acc * 10 + u64::from(digit - b'0'));
        let mut mantissa = digits / 100;
        let round_up = match digits % 100 {
            50 => format!("{:.EXACT_FRACTION_DIGITS$e}", value.abs())
                .bytes()
                .filter(u8::is_ascii_digit)
                .nth(SIGNIFICANT_DIGITS as usize)
                .is_some_and(|digit| digit >= b'5'),
            extra => extra > 50,
        };
        if round_up {
            mantissa += 1;
            if mantissa == 10_u64.pow(SIGNIFICANT_DIGITS as u32) {
                mantissa /= 10;
                exponent += 1;
            }
        }
        Some(Self { mantissa, exponent })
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
            let unit = 10_u64.pow(dropped as u32);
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

/// `value` snapped to 15 significant decimal digits (what Excel stores for
/// display). NaN and infinities are returned unchanged, and so is a value
/// whose snapped form would exceed the `f64` range.
pub(crate) fn snap15(value: f64) -> f64 {
    let already_exact = value.fract() == 0.0 && value.abs() < 1e15;
    if already_exact || !value.is_finite() {
        return value;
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
        Some(units) => format!("{units}e{}", -i64::from(digits))
            .parse::<f64>()
            .map_or(value, |magnitude| magnitude.copysign(value)),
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
