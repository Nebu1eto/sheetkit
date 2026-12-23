//! Rendering of date and time sections.

use super::digits::Digits;
use super::number::push_padded;
use super::tokens::{AmPmStyle, DatePart, ElapsedUnit, Section, Token};
use crate::date_serial::{DateSystem, SerialDay};

const SECONDS_PER_DAY: u64 = 86_400;

const MONTHS: [&str; 12] = [
    "January",
    "February",
    "March",
    "April",
    "May",
    "June",
    "July",
    "August",
    "September",
    "October",
    "November",
    "December",
];

/// Weekday names from Monday.
const WEEKDAYS: [&str; 7] = [
    "Monday",
    "Tuesday",
    "Wednesday",
    "Thursday",
    "Friday",
    "Saturday",
    "Sunday",
];

/// First serial of the 1900 system without a date, that of 10000-01-01.
const SERIAL_LIMIT: f64 = 2_958_466.0;

/// Whether Excel shows `serial` as a date or time: up to 9999-12-31, and not
/// below zero in the 1900 system. The 1904 system shows negative times.
pub(super) fn has_date(serial: f64, date_system: DateSystem) -> bool {
    let limit = date_system.stored_serial(SERIAL_LIMIT);
    match date_system {
        DateSystem::V1900 => (0.0..limit).contains(&serial),
        DateSystem::V1904 => serial.abs() < limit,
    }
}

/// A serial split into the values that date tokens show.
struct Moment {
    /// `None` for a serial without a date.
    date: Option<SerialDay>,
    /// Whole seconds since midnight.
    seconds: u64,
    /// Seconds since midnight before the carry to the next day, in units of
    /// the last fraction digit.
    digits: Digits,
    /// Number of fraction digits in `digits`.
    precision: usize,
    /// Whole seconds of the absolute value of the serial.
    elapsed: u64,
}

impl Moment {
    /// Splits a finite `serial` of `date_system`. The time is rounded once, to
    /// `precision` digits after the second, and carries up to the next day.
    fn new(serial: f64, precision: usize, date_system: DateSystem) -> Self {
        let magnitude = serial.abs();
        let day_seconds = magnitude.fract() * SECONDS_PER_DAY as f64;
        let digits = Digits::scaled(day_seconds, precision as i64);
        let seconds = (precision..digits.len())
            .rev()
            .fold(0, |seconds, position| {
                seconds * 10 + u64::from(digits.digit(position) - b'0')
            });
        let carry = seconds / SECONDS_PER_DAY;
        let seconds = seconds % SECONDS_PER_DAY;
        // The cutoff is 10000-01-01. Only the carry reaches that date, so
        // 2958465.9999999 shows it and 2958466 has no date.
        let date = if (0.0..date_system.stored_serial(SERIAL_LIMIT)).contains(&serial) {
            date_system.day(serial.floor() + carry as f64)
        } else {
            None
        };
        let elapsed = (magnitude as u64)
            .saturating_add(carry)
            .saturating_mul(SECONDS_PER_DAY)
            .saturating_add(seconds);
        Moment {
            date,
            seconds,
            digits,
            precision,
            elapsed,
        }
    }

    /// Whether the serial is zero after rounding.
    fn is_zero(&self) -> bool {
        self.elapsed == 0 && self.digits.trailing_zeros().is_none()
    }
}

/// Appends `serial` as rendered through a date section, with the days of
/// [`SerialDay`]. A serial without a date, which is one below 0 or from 2958466
/// on in the 1900 system, shows 1900-01-01 and no weekday; the time still comes
/// from its fraction. The 1904 system shows a negative serial as its absolute
/// value after a minus sign, also when all shown digits are zero. The 1900
/// system puts the sign before the first elapsed time, and none for a serial
/// that rounds to zero at the last fraction digit.
pub(super) fn push_section(
    out: &mut String,
    serial: f64,
    section: &Section<'_, '_>,
    date_system: DateSystem,
) {
    let parts = || {
        section.tokens.iter().filter_map(|token| match token {
            Token::Date(part) => Some(*part),
            _ => None,
        })
    };
    let precision = parts()
        .map(|part| match part {
            DatePart::FractionalSecond(digits) => usize::from(digits),
            _ => 0,
        })
        .max()
        .unwrap_or(0);
    let twelve_hour = parts().any(|part| matches!(part, DatePart::AmPm(_)));

    let signed = date_system == DateSystem::V1904 && serial < 0.0;
    let moment = Moment::new(
        if signed { -serial } else { serial },
        precision,
        date_system,
    );
    if signed {
        out.push('-');
    }
    let mut sign_pending = serial < 0.0 && !signed && !moment.is_zero();
    for token in section.tokens {
        match token {
            Token::Date(part) => {
                if matches!(part, DatePart::Elapsed(..)) && std::mem::take(&mut sign_pending) {
                    out.push('-');
                }
                push_part(out, *part, &moment, twelve_hour);
            }
            other => out.push_str(other.literal_text()),
        }
    }
}

/// Writes one date or time component.
fn push_part(out: &mut String, part: DatePart, moment: &Moment, twelve_hour: bool) {
    let (year, month, day) = moment
        .date
        .map_or((1900, 1, 1), |date| (date.year, date.month, date.day));
    let hour = moment.seconds / 3_600;
    match part {
        DatePart::Year(0..=2) => push_padded(out, u64::from(year.unsigned_abs() % 100), 2),
        DatePart::Year(_) => push_padded(out, u64::from(year.unsigned_abs()), 4),
        DatePart::Month(width @ 0..=2) => push_padded(out, u64::from(month), width),
        DatePart::Month(width) => push_name(out, MONTHS[month as usize - 1], width),
        DatePart::Day(width @ 0..=2) => push_padded(out, u64::from(day), width),
        DatePart::Day(width) => {
            if let Some(date) = moment.date {
                let name = WEEKDAYS[date.weekday as usize];
                push_name(out, name, width.min(4));
            }
        }
        DatePart::Hour(width) => {
            let hour = match hour % 12 {
                _ if !twelve_hour => hour,
                0 => 12,
                hour => hour,
            };
            push_padded(out, hour, width.min(2));
        }
        DatePart::Minute(width) => push_padded(out, moment.seconds / 60 % 60, width),
        DatePart::Second(width) => push_padded(out, moment.seconds % 60, width.min(2)),
        DatePart::FractionalSecond(digits) => {
            out.push('.');
            for position in (0..moment.precision).rev().take(usize::from(digits)) {
                out.push(char::from(moment.digits.digit(position)));
            }
        }
        DatePart::AmPm(style) => {
            let (morning, afternoon) = match style {
                AmPmStyle::Full => ("AM", "PM"),
                AmPmStyle::Upper => ("A", "P"),
                AmPmStyle::Lower => ("a", "p"),
            };
            out.push_str(if hour < 12 { morning } else { afternoon });
        }
        DatePart::Elapsed(unit, width) => {
            let unit_seconds = match unit {
                ElapsedUnit::Hours => 3_600,
                ElapsedUnit::Minutes => 60,
                ElapsedUnit::Seconds => 1,
            };
            push_padded(out, moment.elapsed / unit_seconds, width);
        }
    }
}

/// Writes an English month or weekday name for a run of `width` letters:
/// three for the abbreviation, five for the initial, else the full name.
fn push_name(out: &mut String, name: &str, width: u8) {
    out.push_str(match width {
        3 => &name[..3],
        5 => &name[..1],
        _ => name,
    });
}
