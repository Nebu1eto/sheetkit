//! Number format renderer: converts a (value, format_code) pair into display text.
//!
//! Supports Excel built-in format IDs 0-49, custom numeric patterns
//! (`0`, `#`, `,`, `.`, `%`, `E+`), date/time patterns (`y`, `m`, `d`,
//! `h`, `s`, `AM/PM`), multi-section formats (up to 4 sections separated
//! by `;`), color codes (`[Red]`, `[Blue]`, etc.), conditional sections
//! (`[>100]`), text format (`@`), and fraction formats (`# ?/?`).
//!
//! The `tokens` submodule parses a code once; the others render its sections.

use std::borrow::Cow;

mod check;
mod datetime;
mod digits;
mod number;
pub(crate) mod tokens;

pub(crate) use check::check_format_code;
use number::format_general;
use tokens::{parse_format, SectionKind};

use crate::date_serial::DateSystem;

/// Map a built-in number format ID (0-49) to its format code string.
pub fn builtin_format_code(id: u32) -> Option<&'static str> {
    match id {
        0 => Some("General"),
        1 => Some("0"),
        2 => Some("0.00"),
        3 => Some("#,##0"),
        4 => Some("#,##0.00"),
        5 => Some("#,##0_);(#,##0)"),
        6 => Some("#,##0_);[Red](#,##0)"),
        7 => Some("#,##0.00_);(#,##0.00)"),
        8 => Some("#,##0.00_);[Red](#,##0.00)"),
        9 => Some("0%"),
        10 => Some("0.00%"),
        11 => Some("0.00E+00"),
        12 => Some("# ?/?"),
        13 => Some("# ??/??"),
        14 => Some("m/d/yyyy"),
        15 => Some("d-mmm-yy"),
        16 => Some("d-mmm"),
        17 => Some("mmm-yy"),
        18 => Some("h:mm AM/PM"),
        19 => Some("h:mm:ss AM/PM"),
        20 => Some("h:mm"),
        21 => Some("h:mm:ss"),
        22 => Some("m/d/yyyy h:mm"),
        37 => Some("#,##0_);(#,##0)"),
        38 => Some("#,##0_);[Red](#,##0)"),
        39 => Some("#,##0.00_);(#,##0.00)"),
        40 => Some("#,##0.00_);[Red](#,##0.00)"),
        41 => Some(r#"_(* #,##0_);_(* \(#,##0\);_(* "-"_);_(@_)"#),
        42 => Some(r#"_("$"* #,##0_);_("$"* \(#,##0\);_("$"* "-"_);_(@_)"#),
        43 => Some(r#"_(* #,##0.00_);_(* \(#,##0.00\);_(* "-"??_);_(@_)"#),
        44 => Some(r#"_("$"* #,##0.00_);_("$"* \(#,##0.00\);_("$"* "-"??_);_(@_)"#),
        45 => Some("mm:ss"),
        46 => Some("[h]:mm:ss"),
        47 => Some("mm:ss.0"),
        48 => Some("##0.0E+0"),
        49 => Some("@"),
        _ => None,
    }
}

/// Format a numeric value using the given format code string.
///
/// Returns the formatted display text. For format codes that contain date/time
/// tokens, the value is interpreted as an Excel serial number of the 1900
/// date system. A code longer than 4,096 bytes is not interpreted; the value
/// is formatted as General. A negative number that rounds to zero has no minus
/// sign unless the code or its fraction format shows one.
pub fn format_number(value: f64, format_code: &str) -> String {
    format_number_in(value, format_code, DateSystem::V1900)
}

/// [`format_number`] for a number of a workbook that uses `date_system`.
///
/// In the 1904 system a date or time section shows a negative number as the
/// date and time of its absolute value after a minus sign.
pub(crate) fn format_number_in(value: f64, format_code: &str, date_system: DateSystem) -> String {
    render(value, format_code, date_system, false).unwrap_or_default()
}

/// [`format_number_in`] for the TEXT function: `None` when the section that
/// applies shows a date or time and `value` has none in `date_system`. Those
/// are the serials after 9999-12-31 and, in the 1900 system, negative numbers.
pub(crate) fn format_dated(
    value: f64,
    format_code: &str,
    date_system: DateSystem,
) -> Option<String> {
    render(value, format_code, date_system, true)
}

/// Text of `value` in `format_code`. `None` only if `needs_date` and a date
/// section applies to a `value` without a date.
fn render(
    value: f64,
    format_code: &str,
    date_system: DateSystem,
    needs_date: bool,
) -> Option<String> {
    if format_code.is_empty() || !value.is_finite() {
        return Some(format_general(value));
    }
    let Ok(format) = parse_format(format_code) else {
        return Some(format_general(value));
    };
    let (section, absolute) = format.section_for(value);
    if needs_date && section.kind == SectionKind::Date && !datetime::has_date(value, date_system) {
        return None;
    }
    // A text section shows no literals, so nothing in it stands for the sign.
    let absolute = absolute && section.kind != SectionKind::Text;
    let value = if absolute { value.abs() } else { value };
    // Most tokens show one character, and grouping adds a few.
    let mut text = String::with_capacity(section.tokens.len() + 8);
    match section.kind {
        SectionKind::Date => datetime::push_section(&mut text, value, &section, date_system),
        _ => number::push_section(&mut text, value, &section),
    }
    Some(text)
}

/// Longest text, in UTF-8 bytes, that a text section may produce. A cell holds
/// 32,767 characters, and a code may repeat `@` thousands of times.
const MAX_SHOWN_TEXT_LEN: usize = 1 << 20;

/// Text that `value`, the text of a cell, shows in the given format code.
///
/// The last section applies if the code has four sections or if that section
/// contains `@`, which stands for `value`; an empty fourth section hides the text.
/// Every other code, and one longer than 4,096 bytes, shows `value` as it is.
/// Returns `None` when the result would be longer than 1 MiB.
pub(crate) fn format_text<'v>(value: &'v str, format_code: &str) -> Option<Cow<'v, str>> {
    let format = parse_format(format_code).ok();
    match format.as_ref().and_then(|format| format.text_section()) {
        Some(section) => {
            number::text_through(value, section.tokens, MAX_SHOWN_TEXT_LEN).map(Cow::Owned)
        }
        None => Some(Cow::Borrowed(value)),
    }
}

/// Format a numeric value using a built-in format ID.
/// Returns `None` if the ID is not a recognized built-in format.
///
/// Not used by SheetKit itself; planned for removal in 2.0.
pub fn format_with_builtin(value: f64, id: u32) -> Option<String> {
    let code = builtin_format_code(id)?;
    Some(format_number(value, code))
}

#[cfg(test)]
mod tests {
    use super::tokens::MAX_FORMAT_CODE_LEN;
    use super::*;

    #[test]
    fn test_builtin_format_codes() {
        for (id, code) in [
            (0, "General"),
            (1, "0"),
            (2, "0.00"),
            (3, "#,##0"),
            (14, "m/d/yyyy"),
            (49, "@"),
        ] {
            assert_eq!(builtin_format_code(id), Some(code), "{id}");
        }
    }

    #[test]
    fn test_builtin_format_code_unknown() {
        assert_eq!(builtin_format_code(100), None);
        assert_eq!(builtin_format_code(50), None);
    }

    #[test]
    fn test_format_general_zero() {
        assert_eq!(format_number(0.0, "General"), "0");
    }

    #[test]
    fn test_format_general_integer() {
        assert_eq!(format_number(42.0, "General"), "42");
        assert_eq!(format_number(-100.0, "General"), "-100");
    }

    #[test]
    fn test_format_general_decimal() {
        assert_eq!(format_number(4.14, "General"), "4.14");
    }

    #[test]
    fn test_format_general_large_number() {
        assert_eq!(format_number(1000000.0, "General"), "1000000");
    }

    #[test]
    fn test_format_integer() {
        assert_eq!(format_number(42.0, "0"), "42");
        assert_eq!(format_number(42.7, "0"), "43");
        assert_eq!(format_number(0.0, "0"), "0");
    }

    #[test]
    fn test_format_decimal_2() {
        assert_eq!(format_number(4.14159, "0.00"), "4.14");
        assert_eq!(format_number(3.0, "0.00"), "3.00");
        assert_eq!(format_number(0.5, "0.00"), "0.50");
    }

    #[test]
    fn test_format_decimal_without_integer_placeholder() {
        assert_eq!(format_number(0.5, ".00"), ".50");
        assert_eq!(format_number(12.5, ".00"), "12.50");
    }

    #[test]
    fn test_format_negative_elapsed_hours() {
        assert_eq!(format_number(-1.5, "[h]:mm"), "-36:00");
    }

    #[test]
    fn test_format_elapsed_bracket_tokens() {
        assert_eq!(format_number(1.5, "[h]"), "36");
        assert_eq!(format_number(1.5, "[mm]"), "2160");
        assert_eq!(format_number(1.5, "[ss]"), "129600");
        assert_eq!(format_number(-1.5, "[mm]"), "-2160");
    }

    #[test]
    fn test_format_thousands() {
        assert_eq!(format_number(1234.0, "#,##0"), "1,234");
        assert_eq!(format_number(1234567.0, "#,##0"), "1,234,567");
        assert_eq!(format_number(999.0, "#,##0"), "999");
        assert_eq!(format_number(0.0, "#,##0"), "0");
    }

    #[test]
    fn test_format_thousands_decimal() {
        assert_eq!(format_number(1234.56, "#,##0.00"), "1,234.56");
        assert_eq!(format_number(0.0, "#,##0.00"), "0.00");
    }

    #[test]
    fn test_format_percent() {
        assert_eq!(format_number(0.75, "0%"), "75%");
        assert_eq!(format_number(0.5, "0%"), "50%");
        assert_eq!(format_number(1.0, "0%"), "100%");
    }

    #[test]
    fn test_format_percent_decimal() {
        assert_eq!(format_number(0.7534, "0.00%"), "75.34%");
        assert_eq!(format_number(0.5, "0.00%"), "50.00%");
    }

    #[test]
    fn test_format_scientific() {
        let result = format_number(1234.5, "0.00E+00");
        assert_eq!(result, "1.23E+03");
    }

    #[test]
    fn test_format_scientific_small() {
        let result = format_number(0.001, "0.00E+00");
        assert_eq!(result, "1.00E-03");
    }

    #[test]
    fn test_format_engineering_notation_and_exponent_width() {
        assert_eq!(format_number(12_345.0, "##0.0E+0"), "12.3E+3");
        assert_eq!(format_number(0.0123, "##0.0E+0"), "12.3E-3");
        assert_eq!(format_number(12_345.0, "0.0E+000"), "1.2E+004");
    }

    #[test]
    fn test_format_date_mdy() {
        // 2024-01-15 = serial 45306
        let serial = crate::cell::date_to_serial(jiff::civil::date(2024, 1, 15));
        assert_eq!(format_number(serial, "m/d/yyyy"), "1/15/2024");
    }

    #[test]
    fn test_format_date_dmy() {
        let serial = crate::cell::date_to_serial(jiff::civil::date(2024, 3, 5));
        assert_eq!(format_number(serial, "d-mmm-yy"), "5-Mar-24");
    }

    #[test]
    fn test_format_date_dm() {
        let serial = crate::cell::date_to_serial(jiff::civil::date(2024, 6, 15));
        assert_eq!(format_number(serial, "d-mmm"), "15-Jun");
    }

    #[test]
    fn test_format_date_my() {
        let serial = crate::cell::date_to_serial(jiff::civil::date(2024, 12, 1));
        assert_eq!(format_number(serial, "mmm-yy"), "Dec-24");
    }

    #[test]
    fn test_format_time_hm_ampm() {
        let serial =
            crate::cell::datetime_to_serial(jiff::civil::date(2024, 1, 1).at(14, 30, 0, 0));
        assert_eq!(format_number(serial, "h:mm AM/PM"), "2:30 PM");
    }

    #[test]
    fn test_format_time_hm_ampm_morning() {
        let serial = crate::cell::datetime_to_serial(jiff::civil::date(2024, 1, 1).at(9, 5, 0, 0));
        assert_eq!(format_number(serial, "h:mm AM/PM"), "9:05 AM");
    }

    #[test]
    fn test_format_time_hms() {
        let serial =
            crate::cell::datetime_to_serial(jiff::civil::date(2024, 1, 1).at(14, 30, 45, 0));
        assert_eq!(format_number(serial, "h:mm:ss"), "14:30:45");
    }

    #[test]
    fn test_format_time_rounding_carries_to_next_day() {
        let serial =
            crate::cell::date_to_serial(jiff::civil::date(2024, 1, 1)) + (86_399.5 / 86_400.0);
        assert_eq!(
            format_number(serial, "m/d/yyyy h:mm:ss"),
            "1/2/2024 0:00:00"
        );
    }

    #[test]
    fn test_format_time_hm_24h() {
        let serial =
            crate::cell::datetime_to_serial(jiff::civil::date(2024, 1, 1).at(14, 30, 0, 0));
        assert_eq!(format_number(serial, "h:mm"), "14:30");
    }

    #[test]
    fn test_format_datetime_combined() {
        let serial =
            crate::cell::datetime_to_serial(jiff::civil::date(2024, 1, 15).at(14, 30, 0, 0));
        assert_eq!(format_number(serial, "m/d/yyyy h:mm"), "1/15/2024 14:30");
    }

    #[test]
    fn test_format_date_yyyy_mm_dd() {
        let serial = crate::cell::date_to_serial(jiff::civil::date(2024, 6, 15));
        assert_eq!(format_number(serial, "yyyy-mm-dd"), "2024-06-15");
    }

    #[test]
    fn test_format_date_dd_mm_yyyy() {
        let serial = crate::cell::date_to_serial(jiff::civil::date(2024, 6, 15));
        assert_eq!(format_number(serial, "dd/mm/yyyy"), "15/06/2024");
    }

    #[test]
    fn test_format_text_passthrough() {
        assert_eq!(format_number(42.0, "@"), "42");
    }

    #[test]
    fn test_format_multi_section_positive_negative() {
        assert_eq!(format_number(42.0, "#,##0;-#,##0"), "42");
        assert_eq!(format_number(-42.0, "#,##0;-#,##0"), "-42");
    }

    #[test]
    fn test_format_multi_section_three_parts() {
        assert_eq!(format_number(42.0, "#,##0;-#,##0;\"zero\""), "42");
        assert_eq!(format_number(-42.0, "#,##0;-#,##0;\"zero\""), "-42");
    }

    #[test]
    fn test_format_color_stripped() {
        assert_eq!(format_number(42.0, "[Red]0"), "42");
        assert_eq!(format_number(42.0, "[Blue]0.00"), "42.00");
    }

    #[test]
    fn test_format_fraction_simple() {
        let result = format_number(1.5, "# ?/?");
        assert_eq!(result, "1 1/2");
    }

    #[test]
    fn test_format_fraction_two_digit() {
        assert_eq!(format_number(0.333, "# ??/??"), "  1/3 ");
    }

    #[test]
    fn test_format_fraction_fixed_denominator() {
        assert_eq!(format_number(1.25, "# ?/8"), "1 2/8");
        assert_eq!(format_number(0.125, "?/16"), "2/16");
    }

    #[test]
    fn test_format_fraction_extreme_inputs_do_not_panic() {
        // Values beyond i64 and user denominators near u64::MAX must not overflow.
        for (value, format) in [
            (42949672964294967296.0, "/?"),
            (1.5, "?/18446744073709551615"),
            (f64::MAX, "# ?/?"),
            (-1.0e19, "?/??"),
            (f64::INFINITY, "?/?"),
            (f64::NAN, "?/?"),
            (1.5, "?/0"),
        ] {
            let rendered = format_number(value, format);
            assert!(!rendered.is_empty(), "{value} {format}");
        }
        // A zero or oversized literal denominator falls back to the best fraction.
        assert_eq!(format_number(1.5, "# ?/0"), "1 1/2");
        assert_eq!(format_number(1.5, "# ?/18446744073709551615"), "1 1/2");
        assert_eq!(format_number(0.5, "?/18446744073709551615"), "1/2");
    }

    #[test]
    fn test_format_optional_fractional_digits() {
        assert_eq!(format_number(1.2, "0.##"), "1.2");
        assert_eq!(format_number(1.0, "0.##"), "1.");
        assert_eq!(format_number(1.2, "0.0#"), "1.2");
    }

    #[test]
    fn test_format_negative_in_parens() {
        let result = format_number(-1234.0, "#,##0_);(#,##0)");
        assert!(result.contains("1,234"), "result was: {}", result);
        assert!(result.contains("("), "result was: {}", result);
    }

    #[test]
    fn test_format_empty_format_uses_general() {
        assert_eq!(format_number(42.0, ""), "42");
    }

    #[test]
    fn test_format_date_long_month() {
        let serial = crate::cell::date_to_serial(jiff::civil::date(2024, 1, 15));
        assert_eq!(format_number(serial, "d mmmm yyyy"), "15 January 2024");
    }

    #[test]
    fn test_format_time_ampm_midnight() {
        let serial = crate::cell::date_to_serial(jiff::civil::date(2024, 1, 1));
        // Midnight = no fractional part
        assert_eq!(format_number(serial, "h:mm AM/PM"), "12:00 AM");
    }

    #[test]
    fn test_format_time_ampm_noon() {
        let serial = crate::cell::datetime_to_serial(jiff::civil::date(2024, 1, 1).at(12, 0, 0, 0));
        assert_eq!(format_number(serial, "h:mm AM/PM"), "12:00 PM");
    }

    #[test]
    fn test_format_builtin_mmss() {
        let serial = crate::cell::datetime_to_serial(jiff::civil::date(2024, 1, 1).at(0, 5, 30, 0));
        assert_eq!(format_number(serial, "mm:ss"), "05:30");
    }

    #[test]
    fn test_format_general_negative_decimal() {
        let result = format_number(-4.14, "General");
        assert_eq!(result, "-4.14");
    }

    #[test]
    fn test_format_date_two_digit_year() {
        let serial = crate::cell::date_to_serial(jiff::civil::date(2024, 6, 15));
        assert_eq!(format_number(serial, "yy"), "24");
    }

    #[test]
    fn test_format_date_edge_serials() {
        // A time that rounds up on 9999-12-31 carries into 10000-01-01;
        // serials with no date, such as those below 0 or from 2958466 on, show
        // 1900-01-01 and no weekday name, as in SheetKit 1.0.
        for (serial, pattern, expected) in [
            (2_958_465.999_999_9, "yyyy-mm-dd", "10000-01-01"),
            (
                2_958_465.999_999_9,
                "yyyy-mm-dd hh:mm:ss",
                "10000-01-01 00:00:00",
            ),
            (0.5, "yyyy-mm-dd", "1900-01-00"),
            (0.999_999_9, "yyyy-mm-dd h:mm", "1900-01-01 0:00"),
            (-0.999_999_9, "yyyy-mm-dd", "1900-01-01"),
            (0.5, "h:mm", "12:00"),
            (-1.0, "yyyy-mm-dd", "1900-01-01"),
            (2_958_466.0, "yyyy-mm-dd", "1900-01-01"),
            (2_958_466.0, "dddd", ""),
            (45_292.25, "dddd h:mm AM/PM", "Monday 6:00 AM"),
        ] {
            assert_eq!(
                format_number(serial, pattern),
                expected,
                "{serial} {pattern}"
            );
        }
    }

    #[test]
    fn test_conditional_two_sections_color_and_condition() {
        // [Red][>100]0;[Blue][<=100]0
        let fmt = "[Red][>100]0;[Blue][<=100]0";
        assert_eq!(format_number(150.0, fmt), "150");
        assert_eq!(format_number(50.0, fmt), "50");
        assert_eq!(format_number(100.0, fmt), "100");
    }

    #[test]
    fn test_conditional_three_sections_cascading() {
        // [>1000]#,##0;[>100]0.0;0.00
        let fmt = "[>1000]#,##0;[>100]0.0;0.00";
        assert_eq!(format_number(5000.0, fmt), "5,000");
        assert_eq!(format_number(500.0, fmt), "500.0");
        assert_eq!(format_number(50.0, fmt), "50.00");
    }

    #[test]
    fn test_conditional_equals_zero() {
        // [=0]"zero";General -- value 0 matches first section, value 42 falls through
        let fmt = "[=0]\"zero\";0";
        assert_eq!(format_number(0.0, fmt), "zero");
        assert_eq!(format_number(42.0, fmt), "42");
    }

    #[test]
    fn test_conditional_with_sign_format() {
        // [Red][>0]+0;[Blue][<0]-0;0
        let fmt = "[Red][>0]+0;[Blue][<0]-0;0";
        assert_eq!(format_number(5.0, fmt), "+5");
        assert_eq!(format_number(-3.0, fmt), "-3");
        assert_eq!(format_number(0.0, fmt), "0");
    }

    #[test]
    fn test_conditional_section_preserves_or_formats_negative_sign_once() {
        assert_eq!(format_number(-3.0, "[<0]0;0"), "-3");
        assert_eq!(format_number(-3.0, "[<0]-0;0"), "-3");
        assert_eq!(format_number(-3.0, "[<0](0);0"), "(3)");
    }

    #[test]
    fn test_format_code_length_bound_falls_back_to_general() {
        let at_bound = format!("0.{}", "0".repeat(MAX_FORMAT_CODE_LEN - 2));
        assert_eq!(format_number(1.5, &at_bound).len(), MAX_FORMAT_CODE_LEN);
        let over_bound = format!("{at_bound}0");
        assert_eq!(format_number(1.5, &over_bound), format_general(1.5));
    }
}
