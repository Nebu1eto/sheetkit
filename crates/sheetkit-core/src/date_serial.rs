//! Civil dates and Excel date serials on integer day arithmetic.
//!
//! SheetKit 1.0 did its date work with chrono's `NaiveDate`, which spans
//! the years -262143..=262142. `jiff::civil::Date` spans only
//! -9999..=9999, so the crate computes dates with the types here instead.
//! They keep chrono 0.4.45's civil date range, -262143-01-01 through
//! 262142-12-31, and implement the proleptic Gregorian calendar and the
//! text parsing and formatting rules SheetKit 1.0 used.
//! `jiff` appears only in the conversions to and from its civil types,
//! which the public functions in [`crate::cell`] and the clocks use.

use std::fmt;
use std::ops::Sub;

use crate::cell::CellValue;

/// Earliest year of chrono's `NaiveDate`.
const MIN_YEAR: i32 = -262_143;
/// Latest year of chrono's `NaiveDate`.
const MAX_YEAR: i32 = 262_142;
/// Days from 1970-01-01 to -262143-01-01, the earliest date.
const MIN_UNIX_DAYS: i64 = days_from_civil(MIN_YEAR as i64, 1, 1);
/// Days from 1970-01-01 to 262142-12-31, the latest date.
const MAX_UNIX_DAYS: i64 = days_from_civil(MAX_YEAR as i64, 12, 31);
/// 1899-12-31, the day before serial 1.
const SERIAL_EPOCH: CivilDate = CivilDate {
    year: 1899,
    month: 12,
    day: 31,
};
/// Number of seconds in a day.
const SECONDS_PER_DAY: f64 = 86_400.0;

/// The day that the date serials stored in a workbook count from.
///
/// The system applies to stored numbers only. [`CellValue::Date`] always
/// holds a serial of the 1900 system: SheetKit adds [`OFFSET_DAYS`] when it
/// reads a date from a 1904 workbook and subtracts it when it writes one.
/// Plain numbers are never changed, and formulas calculate with the stored
/// serials, as in Excel.
///
/// [`OFFSET_DAYS`]: Self::OFFSET_DAYS
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum DateSystem {
    /// Serial 1 is 1900-01-01, and serial 60 is 1900-02-29, a day that does
    /// not exist.
    #[default]
    V1900,
    /// Serial 0 is 1904-01-01, and every serial from there on is a real day.
    /// Workbooks declare it with `date1904`.
    V1904,
}

impl DateSystem {
    /// Days between the 1900 serial and the 1904 serial of the same date.
    pub const OFFSET_DAYS: f64 = 1_462.0;

    /// The 1900 serial of the serial `stored` in this system.
    #[inline]
    pub(crate) fn api_serial(self, stored: f64) -> f64 {
        match self {
            Self::V1900 => stored,
            Self::V1904 => stored + Self::OFFSET_DAYS,
        }
    }

    /// The serial in this system of the 1900 serial `api`.
    #[inline]
    pub(crate) fn stored_serial(self, api: f64) -> f64 {
        match self {
            Self::V1900 => api,
            Self::V1904 => api - Self::OFFSET_DAYS,
        }
    }

    /// `value`, whose dates hold stored serials, with 1900 serials instead.
    pub(crate) fn api_value(self, value: CellValue) -> CellValue {
        match (self, value) {
            (Self::V1904, CellValue::Date(stored)) => CellValue::Date(self.api_serial(stored)),
            (
                Self::V1904,
                CellValue::Formula {
                    expr,
                    result: Some(result),
                },
            ) => CellValue::Formula {
                expr,
                result: Some(Box::new(self.api_value(*result))),
            },
            (_, value) => value,
        }
    }

    /// The stored serial of `date`; negative for a date before the system.
    pub(crate) fn serial_of(self, date: CivilDate) -> f64 {
        self.stored_serial(date_to_serial(date))
    }

    /// The day that Excel shows for the serial `stored`, or `None` for a
    /// negative serial and one that [`serial_to_date`] rejects.
    pub(crate) fn day(self, stored: f64) -> Option<SerialDay> {
        if stored < 0.0 {
            return None;
        }
        let serial = self.api_serial(stored.floor());
        let (year, month, day) = if serial == 0.0 {
            (1900, 1, 0)
        } else if serial == 60.0 {
            (1900, 2, 29)
        } else {
            let date = serial_to_date(serial)?;
            (date.year(), date.month(), date.day())
        };
        // Serial 1 is a Sunday, and the weeks have no gap.
        let weekday = (serial as i64 + 5).rem_euclid(7) as u32;
        Some(SerialDay {
            year,
            month,
            day,
            weekday,
        })
    }

    /// The ISO text of a `t="d"` cell for the 1900 serial `api`, or `None`
    /// when a workbook of this system stores the date as a number: see
    /// [`serial_to_date_cell_text`]. A 1904 workbook has no dates before
    /// 1904-01-01, so it does not get their text either.
    pub(crate) fn date_cell_text(self, api: f64) -> Option<String> {
        match self {
            Self::V1904 if api < Self::OFFSET_DAYS => None,
            _ => serial_to_date_cell_text(api),
        }
    }
}

/// A day of Excel's calendar, which differs from the real one before March
/// 1900: serial 0 is 1900-01-00, serial 60 is 1900-02-29, and the weekdays up
/// to there are one day early. Dates of the API use [`CivilDate`] instead.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct SerialDay {
    pub(crate) year: i32,
    pub(crate) month: u32,
    /// 0 for serial 0.
    pub(crate) day: u32,
    /// Days since Monday.
    pub(crate) weekday: u32,
}

/// The serials that a read returns for the dates of a workbook.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum DateSerials {
    /// Serials of the 1900 system, as the public API reports dates.
    Api(DateSystem),
    /// Serials as the workbook stores them, for formulas and number formats.
    Stored(DateSystem),
}

impl DateSerials {
    /// The serial to return for the number `stored` in a date cell.
    #[inline]
    pub(crate) fn of_number(self, stored: f64) -> f64 {
        match self {
            Self::Api(system) => system.api_serial(stored),
            Self::Stored(_) => stored,
        }
    }

    /// The serial to return for a date spelled as text, given its 1900
    /// serial `api`.
    pub(crate) fn of_text(self, api: f64) -> f64 {
        match self {
            Self::Api(_) => api,
            Self::Stored(system) => system.stored_serial(api),
        }
    }
}

/// Days from 1970-01-01 to `year-month-day` on the proleptic Gregorian
/// calendar. `month` must be 1..=12 and `day` 1..=31; exact for every
/// `i32` year.
const fn days_from_civil(year: i64, month: i64, day: i64) -> i64 {
    let year = if month <= 2 { year - 1 } else { year };
    let era = year.div_euclid(400);
    let year_of_era = year - era * 400;
    // Months counted from March, so the leap day ends the year.
    let month_from_march = (month + 9) % 12;
    let day_of_year = (153 * month_from_march + 2) / 5 + day - 1;
    let day_of_era = year_of_era * 365 + year_of_era / 4 - year_of_era / 100 + day_of_year;
    era * 146_097 + day_of_era - 719_468
}

/// Number of days in `month` (1..=12) of `year`.
fn days_in_month(year: i32, month: u32) -> u32 {
    match month {
        2 if year % 4 == 0 && (year % 100 != 0 || year % 400 == 0) => 29,
        2 => 28,
        4 | 6 | 9 | 11 => 30,
        _ => 31,
    }
}

/// A date on the proleptic Gregorian calendar in chrono's `NaiveDate`
/// range, -262143-01-01 through 262142-12-31.
#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord, Hash)]
pub(crate) struct CivilDate {
    year: i32,
    month: u32,
    day: u32,
}

impl CivilDate {
    /// The date `year-month-day`, or `None` when the day does not exist or
    /// the year is outside -262143..=262142.
    pub(crate) fn from_ymd_opt(year: i32, month: u32, day: u32) -> Option<Self> {
        ((MIN_YEAR..=MAX_YEAR).contains(&year)
            && (1..=12).contains(&month)
            && (1..=days_in_month(year, month)).contains(&day))
        .then_some(Self { year, month, day })
    }

    /// The date `days` after 1970-01-01, or `None` outside the range.
    fn from_unix_days(days: i64) -> Option<Self> {
        if !(MIN_UNIX_DAYS..=MAX_UNIX_DAYS).contains(&days) {
            return None;
        }
        // Inverse of `days_from_civil`, with years starting on March 1.
        let shifted = days + 719_468;
        let era = shifted.div_euclid(146_097);
        let day_of_era = shifted - era * 146_097;
        let year_of_era =
            (day_of_era - day_of_era / 1_460 + day_of_era / 36_524 - day_of_era / 146_096) / 365;
        let day_of_year = day_of_era - (365 * year_of_era + year_of_era / 4 - year_of_era / 100);
        let month_from_march = (5 * day_of_year + 2) / 153;
        let day = day_of_year - (153 * month_from_march + 2) / 5 + 1;
        let month = if month_from_march < 10 {
            month_from_march + 3
        } else {
            month_from_march - 9
        };
        let year = year_of_era + era * 400 + i64::from(month <= 2);
        Some(Self {
            year: i32::try_from(year).ok()?,
            month: u32::try_from(month).ok()?,
            day: u32::try_from(day).ok()?,
        })
    }

    /// Days from 1970-01-01 to this date.
    fn unix_days(self) -> i64 {
        days_from_civil(
            i64::from(self.year),
            i64::from(self.month),
            i64::from(self.day),
        )
    }

    /// The year.
    pub(crate) fn year(self) -> i32 {
        self.year
    }

    /// The month, 1..=12.
    pub(crate) fn month(self) -> u32 {
        self.month
    }

    /// The month counted from zero, 0..=11.
    pub(crate) fn month0(self) -> u32 {
        self.month - 1
    }

    /// The day of the month, 1..=31.
    pub(crate) fn day(self) -> u32 {
        self.day
    }

    /// The date `days` later, or `None` outside the range.
    pub(crate) fn checked_add_days(self, days: i64) -> Option<Self> {
        Self::from_unix_days(self.unix_days().checked_add(days)?)
    }

    /// Parses `text` as chrono 0.4.45 parsed it with `%Y-%m-%d`; see
    /// [`Fields`].
    pub(crate) fn parse_ymd(text: &str) -> Option<Self> {
        let (year, month, day) = ymd_fields(text)?;
        Self::from_parsed(year, month, day)
    }

    /// Parses `text` as chrono 0.4.45 parsed it with `%m/%d/%Y`; see
    /// [`Fields`].
    pub(crate) fn parse_mdy(text: &str) -> Option<Self> {
        let mut fields = Fields::new(text);
        let month = fields.two_digits()?;
        fields.literal('/')?;
        let day = fields.two_digits()?;
        fields.literal('/')?;
        let year = fields.year()?;
        fields.end()?;
        Self::from_parsed(year, month, day)
    }

    /// The date of parsed fields, which chrono validated after parsing.
    fn from_parsed(year: i64, month: i64, day: i64) -> Option<Self> {
        Self::from_ymd_opt(
            i32::try_from(year).ok()?,
            u32::try_from(month).ok()?,
            u32::try_from(day).ok()?,
        )
    }

    /// The same date as a `jiff` date, or `None` when the year is outside
    /// -9999..=9999.
    pub(crate) fn to_jiff(self) -> Option<jiff::civil::Date> {
        jiff::civil::Date::new(
            i16::try_from(self.year).ok()?,
            i8::try_from(self.month).ok()?,
            i8::try_from(self.day).ok()?,
        )
        .ok()
    }
}

impl From<jiff::civil::Date> for CivilDate {
    fn from(date: jiff::civil::Date) -> Self {
        // jiff's years, months, and days are all in range here.
        Self {
            year: i32::from(date.year()),
            month: u32::from(date.month().unsigned_abs()),
            day: u32::from(date.day().unsigned_abs()),
        }
    }
}

impl Sub for CivilDate {
    /// Signed number of days from `rhs` to `self`.
    type Output = i64;

    fn sub(self, rhs: Self) -> i64 {
        self.unix_days() - rhs.unix_days()
    }
}

/// Writes `year` as chrono's `%Y` did: four digits, zero padded, for years
/// 0..=9999, and otherwise a sign followed by at least four digits.
fn write_year(f: &mut fmt::Formatter<'_>, year: i32) -> fmt::Result {
    if (0..10_000).contains(&year) {
        write!(f, "{year:04}")
    } else {
        write!(f, "{year:+05}")
    }
}

impl fmt::Display for CivilDate {
    /// Writes the date as chrono's `%Y-%m-%d`, such as `2024-06-15`,
    /// `-0001-01-01`, or `+10000-01-01`.
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        write_year(f, self.year)?;
        write!(f, "-{:02}-{:02}", self.month, self.day)
    }
}

/// A [`CivilDate`] with a time of day in whole seconds.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) struct CivilDateTime {
    date: CivilDate,
    hour: u32,
    minute: u32,
    second: u32,
}

impl CivilDateTime {
    /// The date-time, or `None` unless `hour` is below 24 and `minute` and
    /// `second` are below 60.
    pub(crate) fn new(date: CivilDate, hour: u32, minute: u32, second: u32) -> Option<Self> {
        (hour < 24 && minute < 60 && second < 60).then_some(Self {
            date,
            hour,
            minute,
            second,
        })
    }

    /// The date.
    pub(crate) fn date(self) -> CivilDate {
        self.date
    }

    /// The hour, 0..=23.
    pub(crate) fn hour(self) -> u32 {
        self.hour
    }

    /// The minute, 0..=59.
    pub(crate) fn minute(self) -> u32 {
        self.minute
    }

    /// The second, 0..=59.
    pub(crate) fn second(self) -> u32 {
        self.second
    }

    /// Parses `text` as chrono 0.4.45 parsed it with `%Y-%m-%dT%H:%M:%S%.f`;
    /// see [`Fields`]. The hour must be 0..=23, the minute 0..=59, and the
    /// second 0..=60, where 60 is a leap second that reads as 59, as
    /// chrono's `second()` reported it. The fraction is dropped.
    pub(crate) fn parse_iso(text: &str) -> Option<Self> {
        let mut fields = Fields::new(text);
        let year = fields.year()?;
        fields.literal('-')?;
        let month = fields.two_digits()?;
        fields.literal('-')?;
        let day = fields.two_digits()?;
        fields.literal('T')?;
        let hour = fields.two_digits()?;
        fields.literal(':')?;
        let minute = fields.two_digits()?;
        fields.literal(':')?;
        let second = fields.two_digits()?;
        fields.fraction()?;
        fields.end()?;
        let date = CivilDate::from_parsed(year, month, day)?;
        if second > 60 {
            return None;
        }
        Self::new(
            date,
            u32::try_from(hour).ok()?,
            u32::try_from(minute).ok()?,
            u32::try_from(second.min(59)).ok()?,
        )
    }

    /// Displays the date-time as chrono's `%Y-%m-%d{separator}%H:%M:%S`,
    /// with the year as in [`CivilDate`]'s `Display`.
    pub(crate) fn format(self, separator: char) -> impl fmt::Display {
        struct Text(CivilDateTime, char);
        impl fmt::Display for Text {
            fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
                let Text(datetime, separator) = *self;
                write!(
                    f,
                    "{}{separator}{:02}:{:02}:{:02}",
                    datetime.date, datetime.hour, datetime.minute, datetime.second
                )
            }
        }
        Text(self, separator)
    }

    /// The same date-time as a `jiff` date-time, or `None` when the year is
    /// outside -9999..=9999.
    pub(crate) fn to_jiff(self) -> Option<jiff::civil::DateTime> {
        let time = jiff::civil::Time::new(
            i8::try_from(self.hour).ok()?,
            i8::try_from(self.minute).ok()?,
            i8::try_from(self.second).ok()?,
            0,
        )
        .ok()?;
        Some(self.date.to_jiff()?.to_datetime(time))
    }
}

impl From<jiff::civil::DateTime> for CivilDateTime {
    /// Drops the fraction of the second.
    fn from(datetime: jiff::civil::DateTime) -> Self {
        Self {
            date: CivilDate::from(datetime.date()),
            hour: u32::from(datetime.hour().unsigned_abs()),
            minute: u32::from(datetime.minute().unsigned_abs()),
            second: u32::from(datetime.second().unsigned_abs()),
        }
    }
}

/// Reads the fields of date text the way chrono 0.4.45 parsed `strftime`
/// items.
///
/// A numeric field first skips leading Unicode whitespace. A year is an
/// optional `+` or `-` sign followed by one or more ASCII digits, or one to
/// four digits without a sign; the other numeric fields are one or two
/// ASCII digits. A literal matches one character exactly. A fraction is
/// either absent or a `.` followed by one or more ASCII digits. The text
/// must end after the last item. A value that overflows `i64` fails.
struct Fields<'a> {
    rest: &'a str,
}

impl<'a> Fields<'a> {
    fn new(text: &'a str) -> Self {
        Self { rest: text }
    }

    /// `%Y`.
    fn year(&mut self) -> Option<i64> {
        self.rest = self.rest.trim_start();
        if let Some(digits) = self.rest.strip_prefix('-') {
            self.rest = digits;
            0i64.checked_sub(self.number(usize::MAX)?)
        } else if let Some(digits) = self.rest.strip_prefix('+') {
            self.rest = digits;
            self.number(usize::MAX)
        } else {
            self.number(4)
        }
    }

    /// `%m`, `%d`, `%H`, `%M`, and `%S`.
    fn two_digits(&mut self) -> Option<i64> {
        self.rest = self.rest.trim_start();
        self.number(2)
    }

    /// One to `max` ASCII digits.
    fn number(&mut self, max: usize) -> Option<i64> {
        let len = self
            .rest
            .bytes()
            .take(max)
            .take_while(u8::is_ascii_digit)
            .count();
        if len == 0 {
            return None;
        }
        let (digits, rest) = self.rest.split_at(len);
        self.rest = rest;
        digits.bytes().try_fold(0i64, |value, digit| {
            value.checked_mul(10)?.checked_add(i64::from(digit - b'0'))
        })
    }

    /// A literal character.
    fn literal(&mut self, literal: char) -> Option<()> {
        self.rest = self.rest.strip_prefix(literal)?;
        Some(())
    }

    /// `%.f`.
    fn fraction(&mut self) -> Option<()> {
        if let Some(fraction) = self.rest.strip_prefix('.') {
            let len = fraction.bytes().take_while(u8::is_ascii_digit).count();
            if len == 0 {
                return None;
            }
            self.rest = &fraction[len..];
        }
        Some(())
    }

    /// The end of the text.
    fn end(&self) -> Option<()> {
        self.rest.is_empty().then_some(())
    }
}

/// Convert a date to an Excel serial number.
///
/// Serial number 1 = January 1, 1900. Accounts for the Excel 1900 leap year
/// bug (serial 60 = the non-existent February 29, 1900).
pub(crate) fn date_to_serial(date: CivilDate) -> f64 {
    let days = (date - SERIAL_EPOCH) as f64;
    // Excel incorrectly considers 1900 a leap year. All dates from
    // March 1, 1900 onward have serial numbers one higher than the
    // actual day count from the epoch.
    if days >= 60.0 {
        days + 1.0
    } else {
        days
    }
}

/// Convert a date-time to an Excel serial number with fractional time.
///
/// The result is the serial of the date (see [`date_to_serial`]) plus the
/// fraction of the day elapsed since midnight (0.5 = noon), so
/// 1899-12-30T12:00:00 gives -0.5.
pub(crate) fn datetime_to_serial(datetime: CivilDateTime) -> f64 {
    let date_part = date_to_serial(datetime.date());
    let seconds_since_midnight = datetime.hour() as f64 * 3600.0
        + datetime.minute() as f64 * 60.0
        + datetime.second() as f64;
    date_part + seconds_since_midnight / SECONDS_PER_DAY
}

/// Convert an Excel serial number to a date.
///
/// Returns `None` for invalid serial numbers (< 1), non-finite values, and
/// serials after 262142-12-31, whose floor is above 95051805.
pub(crate) fn serial_to_date(serial: f64) -> Option<CivilDate> {
    if !serial.is_finite() {
        return None;
    }
    let floored = serial.floor();
    // Reject before the saturating `as i64` cast; the 2^53 bound is far
    // beyond the date range, so checked arithmetic below still applies.
    if !(1.0..=9_007_199_254_740_992.0).contains(&floored) {
        return None;
    }
    let serial_int = floored as i64;
    // Serial 60 = February 29, 1900 (Excel bug -- this date does not exist).
    // Map it to February 28, 1900 for practical purposes.
    if serial_int == 60 {
        return CivilDate::from_ymd_opt(1900, 2, 28);
    }
    // For serial >= 61, subtract 1 to compensate for the phantom leap day.
    let adjusted = if serial_int >= 61 {
        serial_int - 1
    } else {
        serial_int
    };
    SERIAL_EPOCH.checked_add_days(adjusted)
}

/// Convert an Excel serial number to a date-time, the fraction rounded to
/// the nearest second.
///
/// Returns `None` for any serial rejected by [`serial_to_date`] and when the
/// fraction rounds to 24:00:00.
pub(crate) fn serial_to_datetime(serial: f64) -> Option<CivilDateTime> {
    datetime_on(serial_to_date(serial)?, serial)
}

/// `date` at the time that the fraction of `serial` gives, rounded to the
/// nearest second, or `None` when that is 24:00:00.
fn datetime_on(date: CivilDate, serial: f64) -> Option<CivilDateTime> {
    let (hours, minutes, seconds) = clock_time(serial)?;
    CivilDateTime::new(date, hours, minutes, seconds)
}

/// The year, month, and day that `text` in the form of
/// [`CivilDate::parse_ymd`] holds, whether or not they are a date.
pub(crate) fn ymd_fields(text: &str) -> Option<(i64, i64, i64)> {
    let mut fields = Fields::new(text);
    let year = fields.year()?;
    fields.literal('-')?;
    let month = fields.two_digits()?;
    fields.literal('-')?;
    let day = fields.two_digits()?;
    fields.end()?;
    Some((year, month, day))
}

/// `serial` as Excel splits it into a day and a time: the next whole serial
/// when its time rounds to 24:00:00, and otherwise unchanged, as is a negative
/// serial.
pub(crate) fn carry_midnight(serial: f64) -> f64 {
    if serial >= 0.0 && (serial.fract() * SECONDS_PER_DAY).round() >= SECONDS_PER_DAY {
        serial.floor() + 1.0
    } else {
        serial
    }
}

/// Hour, minute, and second that the fraction of `serial` gives, rounded to
/// the nearest second, or `None` when that is 24:00:00.
pub(crate) fn clock_time(serial: f64) -> Option<(u32, u32, u32)> {
    let frac = serial.fract().abs();
    let total_seconds = (frac * SECONDS_PER_DAY).round() as u32;
    let hours = total_seconds / 3600;
    (hours < 24).then_some((hours, total_seconds % 3600 / 60, total_seconds % 60))
}

/// The value text of a `t="d"` cell for `serial`: `YYYY-MM-DDTHH:MM:SS`
/// when [`serial_to_datetime`] converts it to a year in 1..=9999, otherwise
/// `None`. Writers store a serial without this text as a plain number cell,
/// because ISO 8601 text in a date cell has no sign or expanded year.
///
/// Serial 60 has no text either: it is Excel's 1900-02-29, a day that does not
/// exist, and the text of the day before would read back as serial 59.
pub(crate) fn serial_to_date_cell_text(serial: f64) -> Option<String> {
    if serial.floor() == 60.0 {
        return None;
    }
    let datetime = serial_to_datetime(serial)?;
    (1..=9999)
        .contains(&datetime.date().year())
        .then(|| datetime.format('T').to_string())
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Text, its serial as a date cell value, and its DATEVALUE serial in
    /// SheetKit 1.0 (chrono 0.4.45), recorded with the differential harness
    /// against that release.
    const CHRONO_RESULTS: &[(&str, Option<f64>, Option<f64>)] = &[
        ("2024-06-15", Some(45458.0), Some(45458.0)),
        ("2024-6-5", Some(45448.0), Some(45448.0)),
        ("+00002024-1-1", Some(45292.0), Some(45292.0)),
        ("+2024-06-15", Some(45458.0), Some(45458.0)),
        ("-0001-12-31", Some(-693961.0), Some(-693961.0)),
        ("-0-1-1", Some(-693960.0), Some(-693960.0)),
        ("0000-01-01", Some(-693960.0), Some(-693960.0)),
        ("-10000-01-01", Some(-4346385.0), Some(-4346385.0)),
        ("-262143-01-01", Some(-96439724.0), Some(-96439724.0)),
        ("-262144-12-31", None, None),
        ("+9999-12-31", Some(2958465.0), Some(2958465.0)),
        ("10000-01-01", None, None),
        ("+10000-01-01", Some(2958466.0), Some(2958466.0)),
        ("+262142-12-31", Some(95051805.0), Some(95051805.0)),
        ("+262143-01-01", None, None),
        ("20240-01-01", None, None),
        ("2024-\u{a0}1-01", Some(45292.0), Some(45292.0)),
        ("2024- 1- 1", Some(45292.0), Some(45292.0)),
        ("\u{a0}2024-01-01", Some(45292.0), Some(45292.0)),
        ("\u{3000}2024-01-01", Some(45292.0), Some(45292.0)),
        ("\u{200b}2024-01-01", None, None),
        ("2024-001-01", None, None),
        ("2024-1-001", None, None),
        ("2024-13-01", None, None),
        ("2024-00-01", None, None),
        ("2024-02-29", Some(45351.0), Some(45351.0)),
        ("2023-02-29", None, None),
        ("1900-02-29", None, None),
        ("1900-03-01", Some(61.0), Some(61.0)),
        ("2000-02-29", Some(36585.0), Some(36585.0)),
        ("-0004-02-29", Some(-695362.0), Some(-695362.0)),
        ("2024-01-01T10:00:00", Some(45292.416666666664), None),
        ("2024-01-01T10:00:00.250", Some(45292.416666666664), None),
        (
            "2024-01-01T10:00:00.1234567890123456789012345",
            Some(45292.416666666664),
            None,
        ),
        ("2024-01-01T10:00:00.", None, None),
        ("2024-01-01T10:00:00.x", None, None),
        ("2024-01-01T23:59:60", Some(45292.99998842592), None),
        ("2024-01-01T23:59:60.999", Some(45292.99998842592), None),
        ("2024-01-01T23:59:61", None, None),
        ("2024-01-01T24:00:00", None, None),
        ("2024-01-01T1:2:3", Some(45292.04309027778), None),
        ("2024-01-01T 1: 2: 3", Some(45292.04309027778), None),
        ("2024-01-01t10:00:00", None, None),
        ("2024-01-01 10:00:00", None, None),
        ("2024-01-01T10:00", None, None),
        ("2024-01-01T10:00:00Z", None, None),
        ("-10000-01-01T12:00:00", Some(-4346384.5), None),
        ("+10000-01-01T00:00:00", Some(2958466.0), None),
        ("6/1/+00002024", None, Some(45444.0)),
        ("6/1/2024", None, Some(45444.0)),
        ("06/01/2024", None, Some(45444.0)),
        ("6/1/24", None, Some(-685042.0)),
        ("6/1/20240", None, None),
        ("6/1/+10000", None, Some(2958618.0)),
        ("6/1/-10000", None, Some(-4346233.0)),
        ("2/29/2023", None, None),
        ("2/29/2024", None, Some(45351.0)),
        ("13/1/2024", None, None),
        ("\u{ff12}\u{ff10}\u{ff12}\u{ff14}-01-01", None, None),
        ("2024-\u{660}\u{661}-01", None, None),
        ("2024/06/15", None, None),
        ("", None, None),
        ("abc", None, None),
        ("+99999999999999999999-01-01", None, None),
        ("-9223372036854775808-01-01", None, None),
        ("2147483648-01-01", None, None),
        ("+2147483648-01-01", None, None),
    ];

    #[test]
    fn text_parsing_matches_chrono() {
        for &(text, cell, date_value) in CHRONO_RESULTS {
            let parsed_cell = CivilDateTime::parse_iso(text)
                .map(datetime_to_serial)
                .or_else(|| CivilDate::parse_ymd(text).map(date_to_serial));
            assert_eq!(parsed_cell, cell, "date cell {text:?}");
            let parsed_value = CivilDate::parse_ymd(text)
                .or_else(|| CivilDate::parse_mdy(text))
                .map(date_to_serial);
            assert_eq!(parsed_value, date_value, "DATEVALUE {text:?}");
        }
    }

    #[test]
    fn text_output_matches_chrono() {
        // chrono's %Y-%m-%d and %Y-%m-%dT%H:%M:%S for March 4 at 05:06:07.
        for (year, expected) in [
            (-262_143, "-262143-03-04"),
            (-10_000, "-10000-03-04"),
            (-9_999, "-9999-03-04"),
            (-1_000, "-1000-03-04"),
            (-999, "-0999-03-04"),
            (-1, "-0001-03-04"),
            (0, "0000-03-04"),
            (1, "0001-03-04"),
            (999, "0999-03-04"),
            (1_000, "1000-03-04"),
            (9_999, "9999-03-04"),
            (10_000, "+10000-03-04"),
            (99_999, "+99999-03-04"),
            (262_142, "+262142-03-04"),
        ] {
            let date = CivilDate::from_ymd_opt(year, 3, 4).unwrap();
            assert_eq!(date.to_string(), expected);
            let datetime = CivilDateTime::new(date, 5, 6, 7).unwrap();
            assert_eq!(
                datetime.format('T').to_string(),
                format!("{expected}T05:06:07")
            );
            assert_eq!(
                datetime.format(' ').to_string(),
                format!("{expected} 05:06:07")
            );
        }
    }

    #[test]
    fn calendar_is_consistent_at_month_ends_over_the_range_and_daily_over_selected_spans() {
        // chrono 0.4.45's `NaiveDate::MIN` and `NaiveDate::MAX` and their
        // days from 1970-01-01, recorded from that release. The walk below
        // runs over the range the constants give, so they are pinned here.
        assert_eq!(
            (MIN_YEAR, MAX_YEAR, MIN_UNIX_DAYS, MAX_UNIX_DAYS),
            (-262_143, 262_142, -96_465_292, 95_026_236)
        );
        let first = CivilDate::from_ymd_opt(-262_143, 1, 1).unwrap();
        let last = CivilDate::from_ymd_opt(262_142, 12, 31).unwrap();
        assert_eq!(first.unix_days(), -96_465_292);
        assert_eq!(last.unix_days(), 95_026_236);
        assert_eq!(CivilDate::from_unix_days(-96_465_292), Some(first));
        assert_eq!(CivilDate::from_unix_days(95_026_236), Some(last));
        // One day past each end.
        assert_eq!(CivilDate::from_unix_days(-96_465_293), None);
        assert_eq!(CivilDate::from_unix_days(95_026_237), None);
        assert_eq!(CivilDate::from_ymd_opt(-262_144, 12, 31), None);
        assert_eq!(CivilDate::from_ymd_opt(262_143, 1, 1), None);
        assert_eq!(first.checked_add_days(-1), None);
        assert_eq!(last.checked_add_days(1), None);
        // The Gregorian calendar repeats every 400 years, so a span of 400
        // years or more holds every day of the cycle. The spans cover both
        // ends of the range, year 0, 1582, 1900, 2000, and the end of jiff's
        // range in 9999; the walk checks only the first and last day of each
        // month of the other years, which takes far less time than every
        // day of the range.
        let daily = [
            MIN_YEAR..=MIN_YEAR + 399,
            -400..=400,
            1500..=2100,
            9600..=10_400,
            MAX_YEAR - 399..=MAX_YEAR,
        ];
        let mut days = MIN_UNIX_DAYS;
        for year in MIN_YEAR..=MAX_YEAR {
            let leap = year % 4 == 0 && (year % 100 != 0 || year % 400 == 0);
            let every_day = daily.iter().any(|span| span.contains(&year));
            for (month, length) in [
                (1, 31),
                (2, if leap { 29 } else { 28 }),
                (3, 31),
                (4, 30),
                (5, 31),
                (6, 30),
                (7, 31),
                (8, 31),
                (9, 30),
                (10, 31),
                (11, 30),
                (12, 31),
            ] {
                if (year, month) == (1970, 1) {
                    assert_eq!(days, 0, "1970-01-01 is day 0 of the Unix epoch");
                }
                let checked = if every_day {
                    (1..=length).collect::<Vec<_>>()
                } else {
                    vec![1, length]
                };
                for day in checked {
                    let date = CivilDate::from_ymd_opt(year, month, day).unwrap();
                    let at = days + i64::from(day) - 1;
                    assert_eq!(date.unix_days(), at, "{date}");
                    assert_eq!(CivilDate::from_unix_days(at), Some(date));
                }
                assert_eq!(CivilDate::from_ymd_opt(year, month, length + 1), None);
                days += i64::from(length);
            }
        }
        assert_eq!(days, MAX_UNIX_DAYS + 1);
    }

    #[test]
    fn serial_days_follow_excels_calendar() {
        let day = |system: DateSystem, serial| {
            let day = system.day(serial)?;
            Some((day.year, day.month, day.day, day.weekday))
        };
        for (serial, expected) in [
            (0.0, (1900, 1, 0, 5)),
            (0.75, (1900, 1, 0, 5)),
            (1.0, (1900, 1, 1, 6)),
            (59.0, (1900, 2, 28, 1)),
            (60.5, (1900, 2, 29, 2)),
            (61.0, (1900, 3, 1, 3)),
            (45_306.0, (2024, 1, 15, 0)),
            (2_958_465.0, (9999, 12, 31, 4)),
        ] {
            assert_eq!(day(DateSystem::V1900, serial), Some(expected), "{serial}");
        }
        // 1904-01-01 was a Friday, and serial 60 is a day like any other.
        assert_eq!(day(DateSystem::V1904, 0.0), Some((1904, 1, 1, 4)));
        assert_eq!(day(DateSystem::V1904, 60.0), Some((1904, 3, 1, 1)));
        for serial in [-0.5, f64::NAN, f64::INFINITY] {
            assert_eq!(day(DateSystem::V1900, serial), None);
            assert_eq!(day(DateSystem::V1904, serial), None);
        }
    }

    #[test]
    fn serials_cover_the_chrono_range() {
        let max = CivilDate::from_ymd_opt(MAX_YEAR, 12, 31).unwrap();
        assert_eq!(date_to_serial(max), 95_051_805.0);
        assert_eq!(serial_to_date(95_051_805.0), Some(max));
        assert_eq!(serial_to_date(95_051_806.0), None);
        let min = CivilDate::from_ymd_opt(MIN_YEAR, 1, 1).unwrap();
        assert_eq!(date_to_serial(min), -96_439_724.0);
        assert_eq!(min.checked_add_days(-1), None);
        assert_eq!(max.checked_add_days(1), None);
        assert_eq!(
            min.checked_add_days(MAX_UNIX_DAYS - MIN_UNIX_DAYS),
            Some(max)
        );
    }
}
