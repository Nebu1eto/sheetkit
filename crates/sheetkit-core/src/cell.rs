//! Cell value representation.
//!
//! Provides the [`CellValue`] enum which represents the typed value of a
//! single cell in a worksheet. This is the high-level counterpart to the
//! raw XML `Cell` element from `sheetkit-xml`.

use std::fmt;

use jiff::civil::{Date, DateTime};

/// Represents the value of a cell.
#[derive(Debug, Clone, PartialEq, Default)]
pub enum CellValue {
    /// No value (empty cell).
    #[default]
    Empty,
    /// Boolean value.
    Bool(bool),
    /// Numeric value (integers are stored as f64 in Excel).
    Number(f64),
    /// String value.
    String(String),
    /// Formula with optional cached result.
    Formula {
        expr: String,
        result: Option<Box<CellValue>>,
    },
    /// A date/time value stored as an Excel serial number.
    /// Integer part = days since 1899-12-30 (Excel epoch).
    /// Fractional part = time of day (0.5 = noon).
    Date(f64),
    /// Error value (e.g. #DIV/0!, #N/A, #VALUE!).
    Error(String),
    /// Rich text: multiple formatted runs within a single cell.
    RichString(Vec<crate::rich_text::RichTextRun>),
}

/// 2^53: integer-valued numbers below this magnitude are exact in f64 and fit
/// in i64, so display formats them without a decimal point.
pub(crate) const MAX_EXACT_INTEGER_F64: f64 = 9_007_199_254_740_992.0;

impl fmt::Display for CellValue {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            CellValue::Empty => write!(f, ""),
            CellValue::Bool(b) => write!(f, "{}", if *b { "TRUE" } else { "FALSE" }),
            CellValue::Number(n) => {
                // Display integers without decimal point. Below 2^53 every
                // integer is exact, so the i64 cast prints all its digits;
                // larger values use f64 display, which writes the shortest
                // round-trip digits. The cast itself saturates only beyond
                // i64::MAX (about 9.2e18).
                if n.fract() == 0.0 && n.abs() < MAX_EXACT_INTEGER_F64 {
                    write!(f, "{}", *n as i64)
                } else {
                    write!(f, "{n}")
                }
            }
            CellValue::Date(serial) => {
                if let Some(dt) = crate::date_serial::serial_to_datetime(*serial) {
                    if serial.fract() == 0.0 {
                        // Date only, no time component.
                        write!(f, "{}", dt.date())
                    } else {
                        write!(f, "{}", dt.format(' '))
                    }
                } else {
                    write!(f, "{serial}")
                }
            }
            CellValue::String(s) => write!(f, "{s}"),
            CellValue::Formula { result, expr, .. } => {
                if let Some(result) = result {
                    write!(f, "{result}")
                } else {
                    write!(f, "={expr}")
                }
            }
            CellValue::Error(e) => write!(f, "{e}"),
            CellValue::RichString(runs) => {
                write!(f, "{}", crate::rich_text::rich_text_to_plain(runs))
            }
        }
    }
}

impl From<&str> for CellValue {
    fn from(s: &str) -> Self {
        CellValue::String(s.to_string())
    }
}

impl From<String> for CellValue {
    fn from(s: String) -> Self {
        CellValue::String(s)
    }
}

impl From<f64> for CellValue {
    fn from(n: f64) -> Self {
        CellValue::Number(n)
    }
}

impl From<i32> for CellValue {
    fn from(n: i32) -> Self {
        CellValue::Number(f64::from(n))
    }
}

impl From<i64> for CellValue {
    fn from(n: i64) -> Self {
        CellValue::Number(n as f64)
    }
}

impl From<bool> for CellValue {
    fn from(b: bool) -> Self {
        CellValue::Bool(b)
    }
}

impl From<Date> for CellValue {
    fn from(date: Date) -> Self {
        CellValue::Date(date_to_serial(date))
    }
}

impl From<DateTime> for CellValue {
    fn from(datetime: DateTime) -> Self {
        CellValue::Date(datetime_to_serial(datetime))
    }
}

/// Convert a [`jiff::civil::Date`] to an Excel serial number.
///
/// Serial number 1 = January 1, 1900. Accounts for the Excel 1900 leap year
/// bug (serial 60 = the non-existent February 29, 1900).
/// `jiff::civil::Date` covers the years -9999..=9999, so the result is
/// between -4346019 (-9999-01-01) and 2958465 (9999-12-31).
pub fn date_to_serial(date: Date) -> f64 {
    crate::date_serial::date_to_serial(date.into())
}

/// Convert a [`jiff::civil::DateTime`] to an Excel serial number with
/// fractional time.
///
/// The result is the serial of the date (see [`date_to_serial`]) plus the
/// fraction of the day elapsed since midnight (0.5 = noon), so
/// 1899-12-30T12:00:00 gives -0.5. The fraction of the second is ignored.
/// `jiff::civil::DateTime` covers the years -9999..=9999.
pub fn datetime_to_serial(datetime: DateTime) -> f64 {
    crate::date_serial::datetime_to_serial(datetime.into())
}

/// Convert an Excel serial number to a [`jiff::civil::Date`].
///
/// Returns `None` for invalid serial numbers (< 1), non-finite values, and
/// serials whose floor is 2958466 or more: those fall after 9999-12-31, the
/// last date `jiff` represents. Serial 60, the nonexistent 1900-02-29, is
/// 1900-02-28.
pub fn serial_to_date(serial: f64) -> Option<Date> {
    crate::date_serial::serial_to_date(serial)?.to_jiff()
}

/// Convert an Excel serial number to a [`jiff::civil::DateTime`], the
/// fraction rounded to the nearest second.
///
/// Returns `None` for any serial rejected by [`serial_to_date`] and when the
/// fraction rounds to 24:00:00, such as 36526.9999999.
pub fn serial_to_datetime(serial: f64) -> Option<DateTime> {
    crate::date_serial::serial_to_datetime(serial)?.to_jiff()
}

/// ISO 8601 text of `serial`: `YYYY-MM-DD` when it has no fraction and
/// `YYYY-MM-DDTHH:MM:SS` otherwise. Unlike [`serial_to_datetime`], it
/// covers dates through 262142-12-31 and writes years after 9999 with a
/// leading `+`, such as `+10000-01-01`. Returns `None` for a serial below
/// 1, a non-finite one, one after 262142-12-31, and one whose fraction rounds
/// to 24:00:00.
///
/// It is public only for the Node.js binding, which uses it for the `iso`
/// field of date values and the formatted `value` of date cells; it is not
/// a supported Rust API.
#[doc(hidden)]
pub fn serial_to_iso(serial: f64) -> Option<String> {
    crate::date_serial::serial_to_datetime(serial).map(|dt| {
        if serial.fract() == 0.0 {
            dt.date().to_string()
        } else {
            dt.format('T').to_string()
        }
    })
}

/// Returns `true` if the given number format ID is a built-in date or time format.
///
/// Built-in date format IDs: 14-22 and 45-47.
pub fn is_date_num_fmt(num_fmt_id: u32) -> bool {
    matches!(num_fmt_id, 14..=22 | 45..=47)
}

/// Returns `true` if a custom number format string looks like a date/time format.
///
/// Checks for common date/time tokens such as y, m, d, h, s in the format code.
/// Ignores text in quoted strings and escaped characters.
pub fn is_date_format_code(code: &str) -> bool {
    let mut in_quotes = false;
    let mut prev_backslash = false;
    for ch in code.chars() {
        if prev_backslash {
            prev_backslash = false;
            continue;
        }
        if ch == '\\' {
            prev_backslash = true;
            continue;
        }
        if ch == '"' {
            in_quotes = !in_quotes;
            continue;
        }
        if in_quotes {
            continue;
        }
        let lower = ch.to_ascii_lowercase();
        if matches!(lower, 'y' | 'd' | 'h' | 's') {
            return true;
        }
        // 'm' is ambiguous (month vs minute); consider it a date token
        // when not preceded by 'h' or followed by 's'. For simplicity,
        // treat any bare 'm' as a date indicator.
        if lower == 'm' {
            return true;
        }
    }
    false
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_cell_value_default_is_empty() {
        let v = CellValue::default();
        assert_eq!(v, CellValue::Empty);
    }

    #[test]
    fn test_cell_value_from_str() {
        let v: CellValue = "hello".into();
        assert_eq!(v, CellValue::String("hello".to_string()));
    }

    #[test]
    fn test_cell_value_from_string() {
        let v: CellValue = String::from("world").into();
        assert_eq!(v, CellValue::String("world".to_string()));
    }

    #[test]
    fn test_cell_value_from_f64() {
        let v: CellValue = 3.15.into();
        assert_eq!(v, CellValue::Number(3.15));
    }

    #[test]
    fn test_cell_value_from_i32() {
        let v: CellValue = 42i32.into();
        assert_eq!(v, CellValue::Number(42.0));
    }

    #[test]
    fn test_cell_value_from_i64() {
        let v: CellValue = 100i64.into();
        assert_eq!(v, CellValue::Number(100.0));
    }

    #[test]
    fn test_cell_value_from_bool() {
        let v: CellValue = true.into();
        assert_eq!(v, CellValue::Bool(true));

        let v2: CellValue = false.into();
        assert_eq!(v2, CellValue::Bool(false));
    }

    #[test]
    fn number_display_keeps_integers_beyond_i64_range() {
        let display = |n: f64| CellValue::Number(n).to_string();
        assert_eq!(display(-0.0), "0");
        assert_eq!(display(9_007_199_254_740_991.0), "9007199254740991");
        assert_eq!(display(-9_007_199_254_740_991.0), "-9007199254740991");
        assert_eq!(display(9_007_199_254_740_992.0), "9007199254740992");
        assert_eq!(display(1e19), "10000000000000000000");
        assert_eq!(display(-1e19), "-10000000000000000000");
        assert_eq!(display(9_223_372_036_854_775_808.0), "9223372036854776000");
        assert_eq!(
            display(12_345_678_901_234_567_890.0),
            "12345678901234567000"
        );
    }

    #[test]
    fn test_cell_value_display() {
        assert_eq!(CellValue::Empty.to_string(), "");
        assert_eq!(CellValue::Bool(true).to_string(), "TRUE");
        assert_eq!(CellValue::Bool(false).to_string(), "FALSE");
        assert_eq!(CellValue::Number(42.0).to_string(), "42");
        assert_eq!(CellValue::Number(3.15).to_string(), "3.15");
        assert_eq!(CellValue::String("hello".to_string()).to_string(), "hello");
        assert_eq!(
            CellValue::Error("#DIV/0!".to_string()).to_string(),
            "#DIV/0!"
        );
        assert_eq!(
            CellValue::Formula {
                expr: "A1+B1".to_string(),
                result: Some(Box::new(CellValue::Number(42.0))),
            }
            .to_string(),
            "42"
        );
        assert_eq!(
            CellValue::Formula {
                expr: "A1+B1".to_string(),
                result: None,
            }
            .to_string(),
            "=A1+B1"
        );
    }

    // -- Date conversion tests --

    #[test]
    fn test_date_to_serial_jan_1_1900() {
        let date = jiff::civil::date(1900, 1, 1);
        assert_eq!(date_to_serial(date), 1.0);
    }

    #[test]
    fn test_date_to_serial_feb_28_1900() {
        let date = jiff::civil::date(1900, 2, 28);
        assert_eq!(date_to_serial(date), 59.0);
    }

    #[test]
    fn test_date_to_serial_mar_1_1900_accounts_for_leap_year_bug() {
        // March 1, 1900 should be serial 61 (skipping the phantom Feb 29).
        let date = jiff::civil::date(1900, 3, 1);
        assert_eq!(date_to_serial(date), 61.0);
    }

    #[test]
    fn test_date_to_serial_jan_1_2000() {
        let date = jiff::civil::date(2000, 1, 1);
        // Known value: January 1, 2000 = serial 36526 in Excel.
        assert_eq!(date_to_serial(date), 36526.0);
    }

    #[test]
    fn test_date_to_serial_jan_1_1970() {
        let date = jiff::civil::date(1970, 1, 1);
        assert_eq!(date_to_serial(date), 25569.0);
    }

    #[test]
    fn test_serial_to_date_jan_1_1900() {
        let date = serial_to_date(1.0).unwrap();
        assert_eq!(date, jiff::civil::date(1900, 1, 1));
    }

    #[test]
    fn test_serial_to_date_feb_28_1900() {
        let date = serial_to_date(59.0).unwrap();
        assert_eq!(date, jiff::civil::date(1900, 2, 28));
    }

    #[test]
    fn test_serial_to_date_60_phantom_leap_day() {
        // Serial 60 is the phantom Feb 29 1900. We map it to Feb 28.
        let date = serial_to_date(60.0).unwrap();
        assert_eq!(date, jiff::civil::date(1900, 2, 28));
    }

    #[test]
    fn test_serial_to_date_mar_1_1900() {
        let date = serial_to_date(61.0).unwrap();
        assert_eq!(date, jiff::civil::date(1900, 3, 1));
    }

    #[test]
    fn test_serial_to_date_jan_1_2000() {
        let date = serial_to_date(36526.0).unwrap();
        assert_eq!(date, jiff::civil::date(2000, 1, 1));
    }

    #[test]
    fn test_serial_to_date_invalid() {
        assert!(serial_to_date(0.0).is_none());
        assert!(serial_to_date(-1.0).is_none());
    }

    #[test]
    fn test_serial_conversions_are_total_for_extreme_inputs() {
        let extremes = [
            f64::NAN,
            f64::INFINITY,
            f64::NEG_INFINITY,
            1.0e11,
            1.0e14,
            1.0e17,
            1.0e300,
            f64::MAX,
            -1.0e14,
            -1.0e300,
            f64::MIN,
            i64::MAX as f64,
            i64::MIN as f64,
        ];
        for serial in extremes {
            assert!(
                serial_to_date(serial).is_none(),
                "serial_to_date({serial}) must be None"
            );
            assert!(
                serial_to_datetime(serial).is_none(),
                "serial_to_datetime({serial}) must be None"
            );
            assert_eq!(CellValue::Date(serial).to_string(), format!("{serial}"));
        }
    }

    #[test]
    fn test_serial_to_date_upper_boundary_is_jiff_date_max() {
        let max = Date::MAX;
        let serial = date_to_serial(max);
        assert_eq!(serial, 2_958_465.0);
        assert_eq!(serial_to_date(serial), Some(max));
        assert_eq!(serial_to_datetime(serial + 0.5), Some(max.at(12, 0, 0, 0)));
        assert!(serial_to_date(serial + 1.0).is_none());
        assert!(serial_to_datetime(serial + 1.5).is_none());
    }

    #[test]
    fn test_serial_to_datetime_rejects_rounding_to_midnight() {
        // 0.9999999 of a day rounds to 86400 seconds, which is not a time of
        // day.
        assert!(serial_to_datetime(36526.9999999).is_none());
        assert_eq!(
            serial_to_datetime(36526.99999).map(|dt| dt.time()),
            Some(jiff::civil::time(23, 59, 59, 0))
        );
    }

    #[test]
    fn test_date_roundtrip() {
        // Test that date_to_serial -> serial_to_date is a roundtrip for dates
        // after March 1, 1900.
        let dates = vec![
            jiff::civil::date(1900, 3, 1),
            jiff::civil::date(2024, 6, 15),
            jiff::civil::date(1999, 12, 31),
            jiff::civil::date(2100, 1, 1),
        ];
        for date in dates {
            let serial = date_to_serial(date);
            let roundtripped = serial_to_date(serial).unwrap();
            assert_eq!(roundtripped, date, "roundtrip failed for {date}");
        }
    }

    #[test]
    fn test_datetime_to_serial_noon() {
        let dt = jiff::civil::date(2000, 1, 1).at(12, 0, 0, 0);
        let serial = datetime_to_serial(dt);
        // 36526 + 0.5 = 36526.5
        assert!((serial - 36526.5).abs() < 1e-9);
    }

    #[test]
    fn test_datetime_to_serial_with_time() {
        let dt = jiff::civil::date(2000, 1, 1).at(6, 0, 0, 0);
        let serial = datetime_to_serial(dt);
        // 6 AM = 0.25 of a day
        assert!((serial - 36526.25).abs() < 1e-9);
    }

    #[test]
    fn test_serial_to_datetime_noon() {
        let dt = serial_to_datetime(36526.5).unwrap();
        assert_eq!(dt.date(), jiff::civil::date(2000, 1, 1));
        assert_eq!(dt.time(), jiff::civil::time(12, 0, 0, 0));
    }

    #[test]
    fn test_datetime_roundtrip() {
        let dt = jiff::civil::date(2024, 3, 15).at(14, 30, 45, 0);
        let serial = datetime_to_serial(dt);
        let roundtripped = serial_to_datetime(serial).unwrap();
        assert_eq!(roundtripped, dt);
    }

    #[test]
    fn test_cell_value_date_display_date_only() {
        let serial = date_to_serial(jiff::civil::date(2024, 6, 15));
        let cv = CellValue::Date(serial);
        assert_eq!(cv.to_string(), "2024-06-15");
    }

    #[test]
    fn test_cell_value_date_display_with_time() {
        let dt = jiff::civil::date(2024, 6, 15).at(14, 30, 0, 0);
        let serial = datetime_to_serial(dt);
        let cv = CellValue::Date(serial);
        assert_eq!(cv.to_string(), "2024-06-15 14:30:00");
    }

    #[test]
    fn test_cell_value_date_display_matches_sheetkit_1_0() {
        // Output of SheetKit 1.0 (chrono 0.4.45), which displayed dates up to
        // 262142-12-31 and gave years outside 0..=9999 a sign.
        for (serial, expected) in [
            (2_958_465.0, "9999-12-31"),
            (2_958_465.5, "9999-12-31 12:00:00"),
            (2_958_465.999_999_9, "2958465.9999999"),
            (2_958_466.0, "+10000-01-01"),
            (2_958_466.25, "+10000-01-01 06:00:00"),
            (95_051_805.0, "+262142-12-31"),
            (95_051_806.0, "95051806"),
            (0.5, "0.5"),
            (0.0, "0"),
            (-1.0, "-1"),
        ] {
            assert_eq!(CellValue::Date(serial).to_string(), expected, "{serial}");
        }
    }

    #[test]
    fn test_serial_to_iso_matches_sheetkit_1_0() {
        for (serial, expected) in [
            (45_458.0, Some("2024-06-15")),
            (45_458.5, Some("2024-06-15T12:00:00")),
            (2_958_466.0, Some("+10000-01-01")),
            (2_958_466.75, Some("+10000-01-01T18:00:00")),
            (95_051_805.0, Some("+262142-12-31")),
            (95_051_806.0, None),
            (45_458.999_999_9, None),
            (0.5, None),
            (-1.0, None),
            (f64::NAN, None),
        ] {
            assert_eq!(serial_to_iso(serial).as_deref(), expected, "{serial}");
        }
    }

    #[test]
    fn test_public_date_types_serialize_and_deserialize() {
        #[derive(Debug, PartialEq, serde::Serialize, serde::Deserialize)]
        struct Dates {
            date: Date,
            datetime: DateTime,
        }
        let dates = Dates {
            date: serial_to_date(45_458.0).unwrap(),
            datetime: serial_to_datetime(45_458.5).unwrap(),
        };
        let xml = quick_xml::se::to_string(&dates).unwrap();
        assert_eq!(
            xml,
            "<Dates><date>2024-06-15</date><datetime>2024-06-15T12:00:00</datetime></Dates>"
        );
        assert_eq!(quick_xml::de::from_str::<Dates>(&xml).unwrap(), dates);
    }

    #[test]
    fn test_cell_value_from_jiff_date() {
        let date = jiff::civil::date(2024, 1, 1);
        let cv: CellValue = date.into();
        assert_eq!(cv, CellValue::Date(45_292.0));
    }

    #[test]
    fn test_cell_value_from_jiff_datetime() {
        let dt = jiff::civil::date(2024, 1, 1).at(12, 0, 0, 0);
        let cv: CellValue = dt.into();
        assert_eq!(cv, CellValue::Date(45_292.5));
    }

    #[test]
    fn test_is_date_num_fmt() {
        // Date formats: 14-22
        for id in 14..=22 {
            assert!(is_date_num_fmt(id), "expected {id} to be a date format");
        }
        // Time formats: 45-47
        for id in 45..=47 {
            assert!(is_date_num_fmt(id), "expected {id} to be a date format");
        }
        // Not date formats
        assert!(!is_date_num_fmt(0));
        assert!(!is_date_num_fmt(1));
        assert!(!is_date_num_fmt(13));
        assert!(!is_date_num_fmt(23));
        assert!(!is_date_num_fmt(49));
    }

    #[test]
    fn test_is_date_format_code() {
        assert!(is_date_format_code("yyyy-mm-dd"));
        assert!(is_date_format_code("m/d/yyyy"));
        assert!(is_date_format_code("h:mm:ss"));
        assert!(is_date_format_code("dd/mm/yyyy hh:mm"));
        // Not date formats
        assert!(!is_date_format_code("0.00"));
        assert!(!is_date_format_code("#,##0"));
        assert!(!is_date_format_code("0%"));
        // Quoted text should be ignored
        assert!(!is_date_format_code("\"date\"0.00"));
        // Escaped characters should be ignored
        assert!(!is_date_format_code("\\d0.00"));
    }

    #[test]
    fn test_date_early_dates_before_leap_bug() {
        // January 2, 1900 = serial 2
        let date = jiff::civil::date(1900, 1, 2);
        assert_eq!(date_to_serial(date), 2.0);
        assert_eq!(serial_to_date(2.0).unwrap(), date);
    }
}
