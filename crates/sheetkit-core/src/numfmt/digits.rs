//! Decimal digits of a number as Excel stores them for display.
//!
//! Nothing here allocates: a number is a fixed buffer of digits plus a count of
//! zeros after them.

use std::fmt::Write;

/// Significant digits that Excel keeps for display.
pub(super) const SIGNIFICANT_DIGITS: usize = 15;

/// Powers of ten that a 15-digit integer reaches, all exact in binary.
const POWERS_OF_TEN: [f64; SIGNIFICANT_DIGITS + 1] = [
    1e0, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11, 1e12, 1e13, 1e14, 1e15,
];

/// Bound on the relative distance between a number, or its product with an
/// exact power of ten, and the same taken at 15 significant digits. The
/// rounding to 15 digits moves it by at most 5e-15 and the product by 2^-53.
const SNAP_TOLERANCE: f64 = 1e-14;

/// Bytes for the digits of any `u128`.
const BUFFER_LEN: usize = 39;

/// A nonnegative integer as ASCII digits.
#[derive(Debug, Clone)]
pub(super) struct Digits {
    /// The leading digits, aligned to the end of the buffer.
    buffer: [u8; BUFFER_LEN],
    start: usize,
    /// Zeros after the digits in the buffer.
    zeros: usize,
}

impl Digits {
    /// Digits of `value * 10^zeros` without leading zeros; none for zero.
    fn new(value: u128, zeros: usize) -> Self {
        let mut buffer = [b'0'; BUFFER_LEN];
        let mut start = BUFFER_LEN;
        let mut high = value;
        // Division of a `u64` is much cheaper than that of a `u128`.
        let mut low = loop {
            if let Ok(low) = u64::try_from(high) {
                break low;
            }
            start -= 1;
            buffer[start] = b'0' + (high % 10) as u8;
            high /= 10;
        };
        while low > 0 {
            start -= 1;
            buffer[start] = b'0' + (low % 10) as u8;
            low /= 10;
        }
        Digits {
            buffer,
            start,
            zeros: if value == 0 { 0 } else { zeros },
        }
    }

    /// Digits of `value`, with one `0` for zero.
    pub(super) fn integer(value: u128) -> Self {
        let mut digits = Digits::new(value, 0);
        digits.start = digits.start.min(BUFFER_LEN - 1);
        digits
    }

    /// Digits of `|value| * 10^places`, rounded half away from zero to an
    /// integer. The value is taken at 15 significant digits, so 1.005 with two
    /// places gives 101. Positive `places` move the decimal point instead of
    /// multiplying, so they neither overflow nor add rounding noise. `value`
    /// must be finite.
    pub(super) fn scaled(value: f64, places: i64) -> Self {
        let Ok(places) = usize::try_from(places) else {
            let divisor = match POWERS_OF_TEN.get(places.unsigned_abs() as usize) {
                Some(power) => *power,
                None => 10f64.powi(i32::try_from(-places).unwrap_or(i32::MAX)),
            };
            return Digits::scaled(value / divisor, 0);
        };
        if let Some(rounded) = round_directly(value, places) {
            return Digits::new(u128::from(rounded), 0);
        }
        let (mantissa, exponent) = significant_digits(value);
        // How many digits of the mantissa are left of the rounding position.
        let keep = i64::from(exponent) + 1 + places as i64;
        let Ok(keep) = usize::try_from(keep) else {
            return Digits::new(0, 0);
        };
        if keep >= SIGNIFICANT_DIGITS {
            return Digits::new(u128::from(mantissa), keep - SIGNIFICANT_DIGITS);
        }
        let unit = 10u64.pow((SIGNIFICANT_DIGITS - keep) as u32);
        let round_up = mantissa % unit * 2 >= unit;
        Digits::new(u128::from(mantissa / unit + u64::from(round_up)), 0)
    }

    /// Number of digits.
    pub(super) fn len(&self) -> usize {
        BUFFER_LEN - self.start + self.zeros
    }

    /// The digit at `position`, counted from the right; `0` left of the number.
    pub(super) fn digit(&self, position: usize) -> u8 {
        position
            .checked_sub(self.zeros)
            .and_then(|position| (BUFFER_LEN - 1).checked_sub(position))
            .map_or(b'0', |index| self.buffer[index])
    }

    /// Number of zeros at the end; `None` for a number that is zero.
    pub(super) fn trailing_zeros(&self) -> Option<usize> {
        let stored = &self.buffer[self.start..];
        let last = stored.iter().rposition(|digit| *digit != b'0')?;
        Some(stored.len() - 1 - last + self.zeros)
    }

    /// Appends all digits.
    pub(super) fn push_to(&self, out: &mut String) {
        for position in (0..self.len()).rev() {
            out.push(char::from(self.digit(position)));
        }
    }
}

/// `|value| * 10^places` rounded half away from zero, or `None` when binary
/// arithmetic cannot tell the result for the value at 15 significant digits:
/// for large products and next to a half.
fn round_directly(value: f64, places: usize) -> Option<u64> {
    let scaled = value.abs() * POWERS_OF_TEN.get(places)?;
    if scaled >= POWERS_OF_TEN[SIGNIFICANT_DIGITS] {
        return None;
    }
    let whole = scaled.trunc();
    let above_half = scaled - whole - 0.5;
    (above_half.abs() > scaled * SNAP_TOLERANCE)
        .then_some(whole as u64 + u64::from(above_half > 0.0))
}

/// `|value|` rounded to 15 significant digits: the digits as an integer, and
/// the power of ten of the first one. Zero gives 0 and 0. `value` must be
/// finite.
fn significant_digits(value: f64) -> (u64, i32) {
    let mut text = ScientificText {
        bytes: [0; ScientificText::CAPACITY],
        len: 0,
    };
    // The buffer holds the longest text, so writing cannot fail.
    let _ = write!(text, "{:.*e}", SIGNIFICANT_DIGITS - 1, value.abs());
    let mut parts = text.bytes[..text.len].split(|byte| *byte == b'e');
    let mut parse = || {
        let digits = parts.next().unwrap_or_default();
        digits
            .iter()
            .filter(|byte| byte.is_ascii_digit())
            .fold(0, |number, digit| number * 10 + u64::from(digit - b'0'))
    };
    let (mantissa, exponent) = (parse(), parse() as i32);
    let negative = text.bytes[..text.len].contains(&b'-');
    (mantissa, if negative { -exponent } else { exponent })
}

/// Stack buffer for a nonnegative number in scientific notation.
struct ScientificText {
    bytes: [u8; ScientificText::CAPACITY],
    len: usize,
}

impl ScientificText {
    /// A point, `e`, `-`, and three exponent digits besides the mantissa.
    const CAPACITY: usize = SIGNIFICANT_DIGITS + 6;
}

impl Write for ScientificText {
    fn write_str(&mut self, text: &str) -> std::fmt::Result {
        let end = self.len + text.len();
        let target = self.bytes.get_mut(self.len..end).ok_or(std::fmt::Error)?;
        target.copy_from_slice(text.as_bytes());
        self.len = end;
        Ok(())
    }
}

/// Power of ten of the first significant digit of a finite `value`, after
/// rounding to 15 significant digits: 2 for 123, -3 for 0.001, and 0 for 0.
pub(super) fn decimal_exponent(value: f64) -> i32 {
    let magnitude = value.abs();
    if (1.0..POWERS_OF_TEN[SIGNIFICANT_DIGITS]).contains(&magnitude) {
        let exponent = (magnitude as u64).ilog10();
        // Closer to the next power, the rounding may reach it.
        if magnitude < POWERS_OF_TEN[exponent as usize + 1] * (1.0 - SNAP_TOLERANCE) {
            return exponent as i32;
        }
    }
    significant_digits(value).1
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Integer and fraction digits of `|value|` at `decimals` places.
    fn fixed_digits(value: f64, decimals: usize) -> (String, String) {
        let digits = Digits::scaled(value, decimals as i64);
        let mut text = "0".repeat((decimals + 1).saturating_sub(digits.len()));
        digits.push_to(&mut text);
        let fraction = text.split_off(text.len() - decimals);
        (text, fraction)
    }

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

    #[test]
    fn shortcuts_agree_with_the_fifteen_digit_decimal() {
        // Neighbours of powers of ten and of halves, where the binary value and
        // its 15-digit decimal can round differently.
        for power in -5..=15 {
            for factor in [1.0, 0.5, 1.5, 2.5, 1.005, 9.995] {
                let center = (factor * 10f64.powi(power)).to_bits();
                for value in (center - 60..center + 60).map(f64::from_bits) {
                    let (mantissa, exponent) = significant_digits(value);
                    assert_eq!(decimal_exponent(value), exponent, "{value:e}");
                    for places in 0..=6 {
                        let Some(rounded) = round_directly(value, places) else {
                            continue;
                        };
                        let dropped = 14 - exponent - places as i32;
                        let expected = match u32::try_from(dropped) {
                            Ok(0) => mantissa,
                            Ok(dropped @ 1..=18) => {
                                (mantissa + 5 * 10u64.pow(dropped - 1)) / 10u64.pow(dropped)
                            }
                            Ok(_) => 0,
                            Err(_) => mantissa * 10u64.pow(dropped.unsigned_abs()),
                        };
                        assert_eq!(rounded, expected, "{value:e} at {places}");
                    }
                }
            }
        }
    }
}
