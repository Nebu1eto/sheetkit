//! Decimal digits of a number as Excel stores them for display.

/// Significant digits that Excel keeps for display.
const SIGNIFICANT_DIGITS: usize = 15;

/// ASCII digits of `|value|` rounded to 15 significant ones, and the power of
/// ten of the first digit. Zero gives all zeros with power 0. `value` must be
/// finite.
fn significant_digits(value: f64) -> (Vec<u8>, i32) {
    let text = format!("{:.*e}", SIGNIFICANT_DIGITS - 1, value.abs());
    let (mantissa, exponent) = text.split_once('e').unwrap_or((&text, "0"));
    let digits = mantissa.bytes().filter(u8::is_ascii_digit).collect();
    (digits, exponent.parse().unwrap_or(0))
}

/// Power of ten of the first significant digit of a finite `value`, after
/// rounding to 15 significant digits: 2 for 123, -3 for 0.001, and 0 for 0.
pub(super) fn decimal_exponent(value: f64) -> i32 {
    significant_digits(value).1
}

/// Decimal digits of `|value|` rounded half away from zero to `decimals`
/// places: returns (integer digits, fraction digits). The value is taken at 15
/// significant digits, so 1.005 rounds to 1.01. The integer part is `0` for
/// magnitudes below 1. `value` must be finite.
pub(super) fn fixed_digits(value: f64, decimals: usize) -> (String, String) {
    let (digits, exponent) = significant_digits(value);
    // `kept` becomes the digits of the integer `|value| * 10^decimals`.
    let keep = i64::from(exponent) + 1 + decimals as i64;
    let mut kept = Vec::new();
    if let Ok(keep) = usize::try_from(keep) {
        kept.extend(digits.iter().take(keep));
        if digits.get(keep).is_some_and(|digit| *digit >= b'5') {
            increment(&mut kept);
        } else {
            kept.resize(keep, b'0');
        }
    }
    let missing = (decimals + 1).saturating_sub(kept.len());
    let mut integer = "0".repeat(missing);
    integer.extend(kept.into_iter().map(char::from));
    let fraction = integer.split_off(integer.len() - decimals);
    (integer, fraction)
}

/// Adds one to a number given as ASCII digits; no digits stand for zero.
fn increment(digits: &mut Vec<u8>) {
    for digit in digits.iter_mut().rev() {
        if *digit == b'9' {
            *digit = b'0';
        } else {
            *digit += 1;
            return;
        }
    }
    digits.insert(0, b'1');
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn fixed_digits_round_half_away_at_fifteen_digits() {
        for (value, decimals, integer, fraction) in [
            (0.0, 0, "0", ""),
            (0.0, 2, "0", "00"),
            (1.005, 2, "1", "01"),
            (-2.5, 0, "3", ""),
            (0.5, 0, "1", ""),
            (0.4, 0, "0", ""),
            (0.04, 0, "0", ""),
            (0.005, 2, "0", "01"),
            (9.996, 2, "10", "00"),
            (0.1, 20, "0", "10000000000000000000"),
            (1e20, 0, "100000000000000000000", ""),
            (12_345_678_901_234_567_890.0, 0, "12345678901234600000", ""),
            (5e-324, 3, "0", "000"),
        ] {
            let expected = (integer.to_string(), fraction.to_string());
            assert_eq!(fixed_digits(value, decimals), expected, "{value}");
        }
        assert_eq!(fixed_digits(f64::MAX, 0).0.len(), 309);
    }
}
