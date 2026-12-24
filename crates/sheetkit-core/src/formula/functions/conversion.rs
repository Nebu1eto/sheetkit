//! Conversions of text to numbers, and checked conversions from
//! formula-derived numbers to integer domains.
//!
//! Formula arguments are arbitrary `f64` values. Every conversion to an
//! integer type goes through these helpers so non-finite or out-of-range
//! input becomes a spreadsheet error instead of a saturating cast, an
//! arithmetic overflow, or a panic in a downstream constructor.

use crate::date_serial::{ymd_fields, CivilDate, DateSystem};

/// Seconds in a day.
const DAY_SECONDS: f64 = 86_400.0;
/// Longest text that is read as a date or a time.
const MAX_DATE_TEXT_LEN: usize = 40;
/// Years of the dates that text can spell.
const TEXT_YEARS: std::ops::RangeInclusive<i32> = 1900..=9999;

/// The finite number that `text` is written as in plain or scientific
/// notation, as `f64` reads it, or `None`.
#[inline]
pub(crate) fn plain_number(text: &str) -> Option<f64> {
    text.parse().ok().filter(|number: &f64| number.is_finite())
}

/// Whether `text` has a word that is no part of a number, a date, or a time:
/// one longer than the name of a month, or with characters outside ASCII.
/// Settles most text that begins with a digit before anything is parsed.
fn has_foreign_word(text: &str) -> bool {
    let mut letters = 0;
    text.bytes().any(|byte| {
        letters = if byte.is_ascii_alphabetic() {
            letters + 1
        } else {
            0
        };
        letters > 3 || !byte.is_ascii()
    })
}

/// The number that Excel makes of `text` where a formula needs one, or `None`
/// for other text.
///
/// Reads, between spaces, a number with an optional sign, `,` before groups of
/// at least three digits, a fraction (`1 1/2`), a `%` before or after it, a
/// `$`, and parentheses for a negative number, and what [`text_date_time`]
/// reads. The forms are the same on every computer, unlike those of Excel.
pub(crate) fn text_number(text: &str, system: DateSystem) -> Option<f64> {
    if let Some(number) = plain_number(text) {
        return Some(number);
    }
    let text = text.trim_matches(' ');
    if !matches!(
        text.as_bytes().first()?,
        b'0'..=b'9' | b'.' | b'+' | b'-' | b'(' | b'$' | b'%'
    ) || has_foreign_word(text)
    {
        return None;
    }
    signed_number(text)
        .filter(|number| number.is_finite())
        .or_else(|| text_date_time(text, system))
}

/// The number of `text` with its sign or parentheses, `%`, and `$`.
fn signed_number(text: &str) -> Option<f64> {
    let in_parentheses = text
        .strip_prefix('(')
        .and_then(|rest| rest.strip_suffix(')'));
    let body = in_parentheses.unwrap_or(text).trim_matches(' ');
    let percent = body.strip_suffix('%').or_else(|| body.strip_prefix('%'));
    let body = percent.unwrap_or(body).trim_matches(' ');

    let mut sign = in_parentheses.map(|_| -1.0);
    let body = take_sign(body, &mut sign);
    let body = match body.strip_prefix('$') {
        Some(rest) if percent.is_none() => take_sign(rest.trim_start_matches(' '), &mut sign),
        Some(_) => return None,
        None => body,
    };
    let number = match body.split_once(' ') {
        Some((whole, fraction)) if percent.is_none() => {
            digit_groups(whole)? + simple_fraction(fraction)?
        }
        Some(_) => return None,
        None => unsigned_number(body)?,
    };
    let number = if percent.is_some() {
        number / 100.0
    } else {
        number
    };
    Some(sign.unwrap_or(1.0) * number)
}

/// `text` after its sign and the spaces behind it. The sign becomes `sign`
/// unless that is known already.
fn take_sign<'t>(text: &'t str, sign: &mut Option<f64>) -> &'t str {
    if sign.is_some() {
        return text;
    }
    let (value, rest) = match text.as_bytes().first() {
        Some(b'-') => (-1.0, &text[1..]),
        Some(b'+') => (1.0, &text[1..]),
        _ => return text,
    };
    *sign = Some(value);
    rest.trim_start_matches(' ')
}

/// A number without a sign, in which `,` may group the digits before the
/// decimal point.
fn unsigned_number(text: &str) -> Option<f64> {
    if !matches!(text.as_bytes().first()?, b'0'..=b'9' | b'.') {
        return None;
    }
    let whole_end = text.find(['.', 'e', 'E']).unwrap_or(text.len());
    let (whole, rest) = text.split_at(whole_end);
    if !whole.contains(',') {
        return plain_number(text);
    }
    if !is_grouped(whole) {
        return None;
    }
    let mut digits = whole.replace(',', "");
    digits.push_str(rest);
    plain_number(&digits)
}

/// A whole number of digits only, which `,` may group.
fn digit_groups(text: &str) -> Option<f64> {
    let is_whole = |text: &str| {
        text.bytes()
            .all(|byte| byte.is_ascii_digit() || byte == b',')
    };
    is_whole(text).then(|| unsigned_number(text))?
}

/// Whether `,` separates `text` into digits other than zeros and groups of at
/// least three digits.
fn is_grouped(text: &str) -> bool {
    let digits = |group: &str| group.bytes().all(|byte| byte.is_ascii_digit());
    let mut groups = text.split(',');
    groups
        .next()
        .is_some_and(|first| digits(first) && first.bytes().any(|digit| digit != b'0'))
        && groups.all(|group| group.len() >= 3 && digits(group))
}

/// `text` of up to `max_len` digits, or `None`.
fn short_integer(text: &str, max_len: usize) -> Option<u32> {
    let valid =
        (1..=max_len).contains(&text.len()) && text.bytes().all(|byte| byte.is_ascii_digit());
    valid.then(|| text.parse().ok())?
}

/// The value of `3/4`.
fn simple_fraction(text: &str) -> Option<f64> {
    let (numerator, denominator) = text.split_once('/')?;
    let numerator = short_integer(numerator, 5)?;
    let denominator = short_integer(denominator, 5).filter(|&number| number > 0)?;
    Some(f64::from(numerator) / f64::from(denominator))
}

/// The serial in `system` of the date, the time, or the date and time that
/// `text` spells, or `None`.
///
/// Dates are `2024-01-31`, `01/31/2024`, and `31 Jan 2024` from 1900 on and not
/// before a 1904 system; 1900-02-29 is serial 60 of the 1900 system. Times are
/// `12:30`, `12:30:15`, `12:30 PM`, `25:00`, and `12:`. The date and the time come
/// in either order.
pub(crate) fn text_date_time(text: &str, system: DateSystem) -> Option<f64> {
    let text = text.trim_matches(' ');
    if text.len() > MAX_DATE_TEXT_LEN {
        return None;
    }
    if let Some(serial) = time_of_day(text).or_else(|| date_serial(text, system)) {
        return Some(serial);
    }
    text.match_indices(' ').find_map(|(at, _)| {
        let (first, second) = (&text[..at], text[at..].trim_start_matches(' '));
        if let Some(time) = time_of_day(second) {
            return Some(date_serial(first, system)? + time);
        }
        // Excel reads the year after `12:` as minutes.
        let time = time_of_day(first).filter(|_| !first.trim_end_matches(' ').ends_with(':'))?;
        Some(date_serial(second, system)? + time)
    })
}

/// The serial in `system` of the date that `text` spells. Spaces may surround a
/// hyphen.
fn date_serial(text: &str, system: DateSystem) -> Option<f64> {
    if text.contains(" -") || text.contains("- ") {
        let fields: Vec<_> = text
            .split('-')
            .map(|field| field.trim_matches(' '))
            .collect();
        return date_serial(&fields.join("-"), system);
    }
    if system == DateSystem::V1900 && ymd_fields(text) == Some((1900, 2, 29)) {
        return Some(60.0);
    }
    let date = CivilDate::parse_ymd(text)
        .or_else(|| CivilDate::parse_mdy(text))
        .or_else(|| date_with_month_name(text))
        .filter(|date| TEXT_YEARS.contains(&date.year()))?;
    let serial = system.serial_of(date);
    (serial >= 0.0).then_some(serial)
}

/// The date of `31 Jan 2024`.
fn date_with_month_name(text: &str) -> Option<CivilDate> {
    const MONTHS: [&str; 12] = [
        "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
    ];
    let mut fields = text.split(' ');
    let day = short_integer(fields.next()?, 2)?;
    let name = fields.next()?;
    let year = fields.next().filter(|year| year.len() == 4)?;
    if fields.next().is_some() {
        return None;
    }
    let month = (1..)
        .zip(MONTHS)
        .find(|(_, month)| month.eq_ignore_ascii_case(name))?
        .0;
    CivilDate::from_ymd_opt(i32::try_from(short_integer(year, 4)?).ok()?, month, day)
}

/// The part of a day that a time such as `12:30`, `1:02:03.5`, `12:`, `12 : 30`,
/// `12:30 P`, or `12 PM` is. Without AM or PM one of the hours, minutes, and whole seconds may pass 24 or
/// 60.
fn time_of_day(text: &str) -> Option<f64> {
    let (clock, half) = match text.rsplit_once(' ') {
        Some((clock, half)) if half.bytes().all(|byte| byte.is_ascii_alphabetic()) => (clock, half),
        _ => (text, ""),
    };
    let afternoon = match half.to_ascii_uppercase().as_str() {
        "" => None,
        "A" | "AM" => Some(false),
        "P" | "PM" => Some(true),
        _ => return None,
    };
    // One letter is enough after minutes, and a final colon stands before nothing.
    let has_colon = clock.contains(':');
    if half.len() == 1 && !has_colon {
        return None;
    }
    let clock = match clock.trim_end_matches(' ').strip_suffix(':') {
        Some(_) if afternoon.is_some() => return None,
        Some(clock) => clock,
        None => clock,
    };
    let mut fields = clock.split(':').map(|field| field.trim_matches(' '));
    let mut hours = short_integer(fields.next()?, 4)?;
    let minutes = match fields.next() {
        Some(minutes) => short_integer(minutes, 4)?,
        None if afternoon.is_some() || has_colon => 0,
        None => return None,
    };
    let seconds = fields.next().map_or(Some(0.0), seconds)?;
    if fields.next().is_some() {
        return None;
    }
    let passed = [hours >= 24, minutes >= 60, seconds >= 60.0];
    let allowed = usize::from(afternoon.is_none() && seconds.fract() == 0.0);
    if passed.into_iter().filter(|&passed| passed).count() > allowed {
        return None;
    }
    if let Some(afternoon) = afternoon {
        if hours > 12 {
            return None;
        }
        hours = hours % 12 + if afternoon { 12 } else { 0 };
    }
    Some((f64::from(hours) * 3600.0 + f64::from(minutes) * 60.0 + seconds) / DAY_SECONDS)
}

/// The seconds of a time, which may have a decimal part.
fn seconds(text: &str) -> Option<f64> {
    let (whole, decimals) = text.split_once('.').unwrap_or((text, "0"));
    short_integer(whole, 4)?;
    if !decimals.is_empty() {
        short_integer(decimals, 9)?;
    }
    plain_number(text)
}

/// Truncate `value` toward zero and return it when it is finite and lies in
/// the inclusive range `[min, max]`. Returns `None` otherwise.
pub(crate) fn checked_trunc_i64(value: f64, min: i64, max: i64) -> Option<i64> {
    if !value.is_finite() {
        return None;
    }
    let truncated = value.trunc();
    if truncated < min as f64 || truncated > max as f64 {
        return None;
    }
    // In-range after the float comparison; the cast only saturates at the
    // i64::MAX boundary, which the integer comparison below still enforces.
    let integer = truncated as i64;
    (min..=max).contains(&integer).then_some(integer)
}

/// Truncate `value` toward zero into the full `i32` range.
pub(crate) fn checked_trunc_i32(value: f64) -> Option<i32> {
    checked_trunc_i64(value, i64::from(i32::MIN), i64::from(i32::MAX))
        .and_then(|integer| i32::try_from(integer).ok())
}

/// Truncate `value` toward zero into the inclusive `i32` range `[min, max]`.
pub(crate) fn checked_trunc_i32_in(value: f64, min: i32, max: i32) -> Option<i32> {
    checked_trunc_i64(value, i64::from(min), i64::from(max))
        .and_then(|integer| i32::try_from(integer).ok())
}

/// Round `value` down, or up when it is just below an integer: at most 2^-22, or
/// 2^-23 for a negative one. So 3 - 1E-7 is 3 and 3 - 1E-6 is 2.
///
/// Only some functions of Excel do this. `integer_arguments.tsv` among the results
/// of Excel has rows for the integer arguments of all functions.
pub(crate) fn snapped_floor(value: f64) -> f64 {
    const SNAP: f64 = 1.0 / 4_194_304.0;
    let snap = if value < 0.0 { SNAP / 2.0 } else { SNAP };
    (value + snap).floor()
}

/// Like [`snapped_floor`], but a negative `value` gives the same as a positive one,
/// with its sign.
pub(crate) fn snapped_trunc(value: f64) -> f64 {
    snapped_floor(value.abs()).copysign(value)
}

/// Truncate a non-negative character count or position toward zero.
///
/// Returns `None` for non-finite or negative input, also between -1 and 0, since
/// Excel checks the sign before it cuts the fraction off. Finite values beyond
/// `usize::MAX` saturate, because every such count already exceeds any
/// string length; callers must still combine counts with checked or
/// saturating arithmetic.
pub(crate) fn checked_trunc_count(value: f64) -> Option<usize> {
    if !value.is_finite() || value < 0.0 {
        return None;
    }
    let truncated = value.trunc();
    if truncated >= usize::MAX as f64 {
        return Some(usize::MAX);
    }
    Some(truncated as usize)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn text_spells_numbers_the_same_way_everywhere() {
        for (text, number) in [
            ("$5", 5.0),
            ("-$5", -5.0),
            ("$-5", -5.0),
            ("($1,234.50)", -1234.5),
            ("$ 5", 5.0),
            ("1,234,567.5", 1_234_567.5),
            ("12,345E2", 1_234_500.0),
            ("-1 1/2", -1.5),
            ("- 5", -5.0),
            ("+  5%", 0.05),
            ("1234,567", 1_234_567.0),
            ("001,2345,678.5", 12_345_678.5),
            ("2024-01-02 25:00", 45_293.0 + 25.0 / 24.0),
            ("2024-01-02 12:60", 45_293.0 + 13.0 / 24.0),
            ("1,234 1/2", 1234.5),
            ("-5%", -0.05),
            ("%-5", -0.05),
            (".5", 0.5),
            ("01/02/2024", 45_293.0),
            ("1/2/2024", 45_293.0),
            ("1/2/2024 6:00 PM", 45_293.75),
            ("02 jan 2024 12 AM", 45_293.0),
            ("1900-02-29 12:00", 60.5),
            ("12:30:15.5", 45_015.5 / 86_400.0),
            ("12 pm", 0.5),
            ("12:", 0.5),
            ("12 : 30 PM", 45_000.0 / 86_400.0),
            ("12:30 p", 45_000.0 / 86_400.0),
            ("12:30:", 45_000.0 / 86_400.0),
            ("1:2:3.", 3_723.0 / 86_400.0),
            ("25:", 25.0 / 24.0),
            ("2024-01-02 12:", 45_293.5),
            ("12:00  2024-01-02", 45_293.5),
            ("6:00 PM 2 Jan 2024", 45_293.75),
            ("2024 -01- 02", 45_293.0),
        ] {
            assert_eq!(text_number(text, DateSystem::V1900), Some(number), "{text}");
        }
    }

    #[test]
    fn other_text_is_no_number() {
        let long = format!("{} 1", "1".repeat(100));
        for text in [
            "\u{20ac}5",
            "5$",
            "$5%",
            "$",
            "%",
            "%5%",
            "()",
            "(-5)",
            "-(5)",
            "+-5",
            "$$5",
            "1,",
            ",123",
            "1,234,5",
            "1.5,000",
            "1,234 1",
            "1/2",
            "0,123",
            "00,123",
            "1,234,56",
            "12,34,567",
            "1:60:60",
            "24:60",
            "25:60",
            "1:2:60.5",
            "2024-01-02 25:60",
            "2024-01-02 10000:00",
            "5 apples",
            "2024 report",
            "key1",
            "1 1/0",
            "1 1/-2",
            "1.5 1/2",
            "1e999",
            "1,000e999",
            "nan",
            "inf",
            "-inf",
            "(inf)",
            "1/2/24",
            "3/4",
            "2-Jan",
            "Jan 2, 2024",
            "2 January 2024",
            "2 Jan 24",
            "31 Feb 2024",
            "2024-02-30",
            "1.5.2",
            "2024-01-02T12:00",
            "13:00 PM",
            "12:60 PM",
            "12:30PM",
            "PM",
            " PM",
            "12::",
            "12: PM",
            "12: 2024-01-02",
            "12:00 2024-01-02 12:00",
            "12:00 45292",
            ":30",
            "1:2:3:4",
            "-1:00",
            "1:2.5",
            "\t5",
            "5\u{a0}",
            "\u{e9}",
            "1\u{e9}M",
            "5\u{4e2d}",
            &long,
        ] {
            assert_eq!(text_number(text, DateSystem::V1900), None, "{text}");
        }
    }

    #[test]
    fn date_text_gives_the_serial_of_the_date_system() {
        for (text, number) in [
            ("2024-01-02", Some(43_831.0)),
            ("1904-01-01 12:00", Some(0.5)),
            ("1903-12-31", None),
            ("1900-02-29", None),
            ("12:00", Some(0.5)),
            ("12%", Some(0.12)),
        ] {
            assert_eq!(text_number(text, DateSystem::V1904), number, "{text}");
        }
        assert_eq!(text_date_time("5", DateSystem::V1900), None);
        assert_eq!(text_date_time("12%", DateSystem::V1900), None);
    }

    #[test]
    fn trunc_i64_rejects_non_finite_and_out_of_range() {
        assert_eq!(checked_trunc_i64(f64::NAN, -10, 10), None);
        assert_eq!(checked_trunc_i64(f64::INFINITY, -10, 10), None);
        assert_eq!(checked_trunc_i64(10.9, -10, 10), Some(10));
        assert_eq!(checked_trunc_i64(-10.9, -10, 10), Some(-10));
        assert_eq!(checked_trunc_i64(11.0, -10, 10), None);
        assert_eq!(checked_trunc_i64(1e300, i64::MIN, i64::MAX), None);
        assert_eq!(checked_trunc_i64(-0.5, 0, 1), Some(0));
    }

    #[test]
    fn trunc_i32_covers_full_and_bounded_ranges() {
        assert_eq!(checked_trunc_i32(2_147_483_647.9), Some(i32::MAX));
        assert_eq!(checked_trunc_i32(2_147_483_648.0), None);
        assert_eq!(checked_trunc_i32(-2_147_483_648.5), Some(i32::MIN));
        assert_eq!(checked_trunc_i32(-2_147_483_649.0), None);
        assert_eq!(checked_trunc_i32_in(5.0, 0, 4), None);
        assert_eq!(checked_trunc_i32_in(4.2, 0, 4), Some(4));
    }

    #[test]
    fn trunc_count_saturates_large_and_rejects_negative() {
        assert_eq!(checked_trunc_count(-1.0), None);
        assert_eq!(checked_trunc_count(-0.5), None);
        assert_eq!(checked_trunc_count(-0.0), Some(0));
        assert_eq!(checked_trunc_count(f64::NAN), None);
        assert_eq!(checked_trunc_count(1e30), Some(usize::MAX));
        assert_eq!(checked_trunc_count(3.7), Some(3));
    }
}
