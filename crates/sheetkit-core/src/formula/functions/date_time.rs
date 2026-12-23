//! Date/time formula functions: DATE, TODAY, NOW, YEAR, MONTH, DAY, HOUR,
//! MINUTE, SECOND, DATEDIF, EDATE, EOMONTH, DATEVALUE, WEEKDAY, WEEKNUM,
//! NETWORKDAYS, WORKDAY.

use std::time::SystemTime;

use jiff::tz::TimeZone;

use crate::cell::CellValue;
use crate::date_serial::{
    carry_midnight, clock_time, datetime_to_serial, ymd_fields, CivilDate, CivilDateTime,
    DateSystem, SerialDay,
};
use crate::error::Result;
use crate::formula::ast::Expr;
use crate::formula::eval::{coerce_to_string, Evaluator};
use crate::formula::functions::conversion::{
    checked_trunc_i32, checked_trunc_i64, plain_number, text_date_time, text_number,
};
use crate::formula::functions::{cell_value_as_text, check_arg_count, range_arg};

/// One past the largest Excel date serial (9999-12-31 23:59:59) in the 1900
/// system.
const MAX_DATE_SERIAL_EXCLUSIVE: f64 = 2_958_466.0;
/// Largest year representable in an Excel date.
const MAX_EXCEL_YEAR: i32 = 9999;

fn num_error() -> CellValue {
    CellValue::Error("#NUM!".to_string())
}

/// Whether `serial` is one of `system`: not negative and not after 9999-12-31.
fn is_date_serial(serial: f64, system: DateSystem) -> bool {
    (0.0..system.stored_serial(MAX_DATE_SERIAL_EXCLUSIVE)).contains(&serial)
}

/// The day of a serial of `system` on Excel's calendar, or `None` for a number
/// outside it.
pub(super) fn serial_day(serial: f64, system: DateSystem) -> Option<SerialDay> {
    is_date_serial(serial, system).then(|| system.day(serial))?
}

/// The day that YEAR, MONTH, DAY, and WEEKDAY read from a serial of `system`,
/// whose time is rounded to the second first, or `None` for a number outside it.
fn rounded_serial_day(serial: f64, system: DateSystem) -> Option<SerialDay> {
    serial_day(carry_midnight(serial), system)
}

/// The hour, minute, and second of a serial of `system`, rounded like the day of
/// [`rounded_serial_day`], or `None` for a number outside it.
fn serial_time(serial: f64, system: DateSystem) -> Option<(u32, u32, u32)> {
    let serial = carry_midnight(serial);
    is_date_serial(serial, system).then(|| clock_time(serial))?
}

/// The error of the functions that read dates for a `value` without one: #NUM!
/// for a number outside `system` once its time is rounded, and otherwise
/// #VALUE!, as for text that spells a date after 9999.
fn no_date_error(value: &CellValue, system: DateSystem) -> CellValue {
    match to_serial(value, system) {
        Ok(serial) if !is_date_serial(carry_midnight(serial), system) => num_error(),
        _ => CellValue::Error("#VALUE!".to_string()),
    }
}

/// Convert a CellValue to an Excel serial number of `system`.
fn to_serial(v: &CellValue, system: DateSystem) -> std::result::Result<f64, CellValue> {
    match v {
        CellValue::Number(n) => Ok(*n),
        CellValue::Date(n) => Ok(*n),
        CellValue::String(_) | CellValue::RichString(_) => {
            text_number(&cell_value_as_text(v), system)
                .ok_or_else(|| CellValue::Error("#VALUE!".to_string()))
        }
        CellValue::Bool(b) => Ok(if *b { 1.0 } else { 0.0 }),
        CellValue::Empty => Ok(0.0),
        _ => Err(CellValue::Error("#VALUE!".to_string())),
    }
}

/// The serial in `system` of the date that the text of a holiday spells, or
/// `None` when it is not a date or one before a 1904 system.
///
/// 1900-02-29 is serial 60 of the 1900 system.
fn date_text_serial(text: &str, system: DateSystem) -> Option<f64> {
    if system == DateSystem::V1900 && ymd_fields(text) == Some((1900, 2, 29)) {
        return Some(60.0);
    }
    let serial = system.serial_of(parse_date_string(text)?);
    (system == DateSystem::V1900 || serial >= 0.0).then_some(serial)
}

/// The first day, counted from Monday = 0, of the week that the return types
/// 11 (Monday) to 17 (Sunday) of WEEKDAY and WEEKNUM select.
fn week_start(return_type: i32) -> Option<u32> {
    u32::try_from(return_type.checked_sub(11)?)
        .ok()
        .filter(|&start| start < 7)
}

/// Parse common date string formats: YYYY-MM-DD and MM/DD/YYYY.
fn parse_date_string(s: &str) -> Option<CivilDate> {
    if let Some(d) = CivilDate::parse_ymd(s) {
        return Some(d);
    }
    if let Some(d) = CivilDate::parse_mdy(s) {
        return Some(d);
    }
    None
}

/// Add months to a date, clamping to end of month if needed. Returns `None`
/// when the result falls outside the [`CivilDate`] range.
fn add_months_to_date(date: CivilDate, months: i64) -> Option<CivilDate> {
    let total_months = i64::from(date.year())
        .checked_mul(12)?
        .checked_add(i64::from(date.month0()))?
        .checked_add(months)?;
    let new_year = i32::try_from(total_months.div_euclid(12)).ok()?;
    let new_month = u32::try_from(total_months.rem_euclid(12) + 1).ok()?;
    let max_day = last_day_of_month(new_year, new_month);
    let new_day = date.day().min(max_day);
    CivilDate::from_ymd_opt(new_year, new_month, new_day)
}

/// First year that EDATE and EOMONTH give, in both date systems: a 1904
/// workbook shows the years before 1904 as negative serials.
const FIRST_SHIFTED_YEAR: i32 = 1900;

/// Shift a year and month by `months`, rejecting results before
/// [`FIRST_SHIFTED_YEAR`] and after 9999.
pub(super) fn shift_month(year: i32, month: u32, months: i64) -> Option<(i32, u32)> {
    let total = i64::from(year)
        .checked_mul(12)?
        .checked_add(i64::from(month) - 1)?
        .checked_add(months)?;
    let new_year = i32::try_from(total.div_euclid(12)).ok()?;
    if !(FIRST_SHIFTED_YEAR..=MAX_EXCEL_YEAR).contains(&new_year) {
        return None;
    }
    let new_month = u32::try_from(total.rem_euclid(12) + 1).ok()?;
    Some((new_year, new_month))
}

/// Serial of `day`, at most the last one, in the given month; day 0 is the day
/// before the first.
pub(super) fn month_day_serial(year: i32, month: u32, day: u32, system: DateSystem) -> Option<f64> {
    let first = CivilDate::from_ymd_opt(year, month, 1)?;
    Some(system.serial_of(first) + f64::from(day) - 1.0)
}

/// Last day of the given month on the calendar of `system`, which has
/// 1900-02-29 in the 1900 system.
fn last_serial_day(year: i32, month: u32, system: DateSystem) -> u32 {
    match (system, year, month) {
        (DateSystem::V1900, 1900, 2) => 29,
        _ => last_day_of_month(year, month),
    }
}

/// Return the last day of the given month.
pub(super) fn last_day_of_month(year: i32, month: u32) -> u32 {
    match month {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
        4 | 6 | 9 | 11 => 30,
        2 => {
            if (year % 4 == 0 && year % 100 != 0) || year % 400 == 0 {
                29
            } else {
                28
            }
        }
        _ => 30,
    }
}

/// How WORKDAY or NETWORKDAYS converts a date argument or a holiday.
pub(super) type ToSerialDay = fn(&CellValue, DateSystem) -> std::result::Result<i64, CellValue>;

/// The day of the start or end argument `value` of WORKDAY or NETWORKDAYS, of
/// which `to_day` converts the number. Text may have any form that
/// [`text_number`] reads.
fn start_or_end_serial(
    value: &CellValue,
    system: DateSystem,
    to_day: ToSerialDay,
) -> std::result::Result<i64, CellValue> {
    match value {
        CellValue::String(_) | CellValue::RichString(_) => {
            to_day(&CellValue::Number(to_serial(value, system)?), system)
        }
        _ => to_day(value, system),
    }
}

/// [`workday_serial`] with the errors of NETWORKDAYS: those of
/// [`no_date_error`].
fn networkday_serial(value: &CellValue, system: DateSystem) -> std::result::Result<i64, CellValue> {
    workday_serial(value, system).map_err(|error| match value {
        CellValue::Error(_) => error,
        _ => no_date_error(value, system),
    })
}

/// Number of weekdays from the serial day `start` to `end`, both included.
fn weekday_count(start: i64, end: i64) -> i64 {
    let days = end - start + 1;
    let partial_week = start..start + days % 7;
    days / 7 * 5 + partial_week.filter(|&day| is_serial_weekday(day)).count() as i64
}

/// Integer serial day for WORKDAY on Excel's serial calendar. It is a serial
/// of the 1900 system, whose weekdays [`is_serial_weekday`] knows, also for a
/// `value` of the 1904 system.
///
/// Text counts only as a plain number or a date, since holidays are read from
/// cells; [`start_or_end_serial`] reads the other forms.
///
/// Error values propagate, unconvertible text returns `#VALUE!`, and
/// negative, non-finite, or post-9999 serials return `#NUM!`.
pub(super) fn workday_serial(
    value: &CellValue,
    system: DateSystem,
) -> std::result::Result<i64, CellValue> {
    if let CellValue::Error(error) = value {
        return Err(CellValue::Error(error.clone()));
    }
    let serial = match value {
        CellValue::String(text) => plain_number(text)
            .or_else(|| date_text_serial(text, system))
            .ok_or_else(|| CellValue::Error("#VALUE!".to_string()))?,
        CellValue::RichString(_) => return Err(CellValue::Error("#VALUE!".to_string())),
        _ => to_serial(value, system)?,
    };
    if !is_date_serial(serial, system) {
        return Err(num_error());
    }
    Ok(system.api_serial(serial.floor()) as i64)
}

/// Whether a serial day is Monday..Friday. Excel's serial calendar is
/// uniform, so serial 0 is a Saturday and serial 1 a Sunday.
pub(super) fn is_serial_weekday(serial: i64) -> bool {
    serial.rem_euclid(7) >= 2
}

fn add_serial_weekdays(mut serial: i64, mut days: u64, direction: i64) -> Option<i64> {
    while days > 0 && !is_serial_weekday(serial) {
        serial = serial.checked_add(direction)?;
        if is_serial_weekday(serial) {
            days -= 1;
        }
    }
    if days == 0 {
        return Some(serial);
    }

    let weeks = days / 5;
    if weeks > 0 {
        let calendar_days = i64::try_from(weeks).ok()?.checked_mul(7)?;
        serial = serial.checked_add(direction.checked_mul(calendar_days)?)?;
        days %= 5;
    }
    while days > 0 {
        serial = serial.checked_add(direction)?;
        if is_serial_weekday(serial) {
            days -= 1;
        }
    }
    Some(serial)
}

/// Collect the holidays of WORKDAY or NETWORKDAYS, converted by `to_day`, as
/// sorted, deduplicated weekday serials.
///
/// Evaluation work proportional to the number of holiday values is charged
/// before they are converted and sorted.
fn holiday_serials(
    args: &[Expr],
    ctx: &mut Evaluator,
    to_day: ToSerialDay,
) -> Result<std::result::Result<Vec<i64>, CellValue>> {
    #[cfg(test)]
    if crate::formula::eval::range_read_mode() == crate::formula::eval::RangeReadMode::Reference {
        return super::dense_reference::holiday_serials(args, ctx, to_day);
    }
    if args.len() < 3 {
        return Ok(Ok(Vec::new()));
    }
    let values = range_arg(&args[2], ctx)?;
    ctx.charge_evaluation_work(values.len())?;
    let mut holidays = Vec::new();
    for (_, value) in values.non_empty() {
        match to_day(value, ctx.date_system()) {
            Ok(serial) if is_serial_weekday(serial) => holidays.push(serial),
            Ok(_) => {}
            Err(error) => return Ok(Err(error)),
        }
    }
    holidays.sort_unstable();
    holidays.dedup();
    Ok(Ok(holidays))
}

/// DATE(year, month, day) - constructs a date serial number.
///
/// Arguments are truncated toward zero. Years below 1900 are offset by 1900;
/// month and day overflow roll into later or earlier periods. Returns
/// `#NUM!` for a non-finite argument, an argument outside the `i32` range
/// after truncation, a year outside 0..=9999 after truncation, and a
/// resulting date before serial 0 (1899-12-31, or 1904-01-01 in the 1904
/// system) or after 9999-12-31.
pub fn fn_date(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("DATE", args, 3, 3)?;
    let year = ctx.eval_number(&args[0])?;
    let month = ctx.eval_number(&args[1])?;
    let day = ctx.eval_number(&args[2])?;
    let (Some(year), Some(month)) = (checked_trunc_i32(year), checked_trunc_i32(month)) else {
        return Ok(num_error());
    };
    if !(0..=MAX_EXCEL_YEAR).contains(&year) || i16::try_from(month).is_err() {
        return Ok(num_error());
    }
    // Excel counts every day outside the 16-bit integers as the largest one.
    let day = checked_trunc_i64(day, i64::from(i16::MIN), i64::from(i16::MAX))
        .unwrap_or(i64::from(i16::MAX));
    let adj_year = if year < 1900 { year + 1900 } else { year };

    let system = ctx.date_system();
    let result = CivilDate::from_ymd_opt(adj_year, 1, 1)
        .and_then(|base| add_months_to_date(base, i64::from(month) - 1))
        .and_then(|first| {
            if system == DateSystem::V1900 && first.year() >= 1900 {
                // Counting in serials passes over 1900-02-29.
                return Some(system.serial_of(first) + (day - 1) as f64);
            }
            let date = first.checked_add_days(day - 1)?;
            Some(system.serial_of(date))
        })
        .filter(|serial| is_date_serial(*serial, system));
    match result {
        Some(serial) => Ok(CellValue::Date(serial)),
        None => Ok(num_error()),
    }
}

/// The current instant and the local time zone, [`TimeZone::system`].
///
/// jiff reuses a zone it found for up to five minutes. Otherwise it takes
/// the zone from the `TZ` environment variable when that is set and from
/// the platform setting when it is not. Zone names resolve in the first
/// time zone database jiff finds: a zoneinfo directory (`TZDIR`, then the
/// standard locations on Unix), then Android's concatenated database
/// (tried first on Android), then the copy jiff bundles on Windows and
/// wasm. See that function's documentation for the lookup on each
/// platform. A failed lookup, including one for an invalid `TZ`, is not
/// cached and yields `Etc/Unknown`, a zone that behaves like UTC.
fn system_clock() -> (SystemTime, TimeZone) {
    // Tests set the clock and zone through these calls.
    #[cfg(test)]
    use crate::test_clock::{time::SystemTime, tz::TimeZone};
    (SystemTime::now(), TimeZone::system())
}

/// Local date and time of the system clock, or `None` when the clock is
/// outside the range of `jiff::Timestamp`, -009999-01-02T01:59:59Z through
/// 9999-12-30T22:00:00.999999999Z.
fn local_now() -> Option<CivilDateTime> {
    let (instant, zone) = system_clock();
    let timestamp = jiff::Timestamp::try_from(instant).ok()?;
    Some(zone.to_datetime(timestamp).into())
}

/// TODAY() - returns today's date serial number in the local time zone, or
/// `#NUM!` when the system clock is outside the supported range.
pub fn fn_today(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("TODAY", args, 0, 0)?;
    let Some(now) = local_now() else {
        return Ok(num_error());
    };
    let today = now.date();
    Ok(CellValue::Date(ctx.date_system().serial_of(today)))
}

/// NOW() - returns the current local date and time serial number, or
/// `#NUM!` when the system clock is outside the supported range.
pub fn fn_now(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("NOW", args, 0, 0)?;
    let Some(now) = local_now() else {
        return Ok(num_error());
    };
    let serial = ctx.date_system().stored_serial(datetime_to_serial(now));
    Ok(CellValue::Date(serial))
}

/// YEAR(serial_number) - extracts the year from a date serial.
pub fn fn_year(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("YEAR", args, 1, 1)?;
    let v = ctx.eval_expr(&args[0])?;
    match to_serial(&v, ctx.date_system()) {
        Ok(serial) => match rounded_serial_day(serial, ctx.date_system()) {
            Some(day) => Ok(CellValue::Number(day.year as f64)),
            None => Ok(no_date_error(&v, ctx.date_system())),
        },
        Err(e) => Ok(e),
    }
}

/// MONTH(serial_number) - extracts the month from a date serial.
pub fn fn_month(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("MONTH", args, 1, 1)?;
    let v = ctx.eval_expr(&args[0])?;
    match to_serial(&v, ctx.date_system()) {
        Ok(serial) => match rounded_serial_day(serial, ctx.date_system()) {
            Some(day) => Ok(CellValue::Number(day.month as f64)),
            None => Ok(no_date_error(&v, ctx.date_system())),
        },
        Err(e) => Ok(e),
    }
}

/// DAY(serial_number) - extracts the day from a date serial.
pub fn fn_day(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("DAY", args, 1, 1)?;
    let v = ctx.eval_expr(&args[0])?;
    match to_serial(&v, ctx.date_system()) {
        Ok(serial) => match rounded_serial_day(serial, ctx.date_system()) {
            Some(day) => Ok(CellValue::Number(day.day as f64)),
            None => Ok(no_date_error(&v, ctx.date_system())),
        },
        Err(e) => Ok(e),
    }
}

/// HOUR(serial_number) - extracts the hour from a datetime serial.
pub fn fn_hour(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("HOUR", args, 1, 1)?;
    let v = ctx.eval_expr(&args[0])?;
    match to_serial(&v, ctx.date_system()) {
        Ok(serial) => match serial_time(serial, ctx.date_system()) {
            Some((hour, _, _)) => Ok(CellValue::Number(hour as f64)),
            None => Ok(no_date_error(&v, ctx.date_system())),
        },
        Err(e) => Ok(e),
    }
}

/// MINUTE(serial_number) - extracts the minute from a datetime serial.
pub fn fn_minute(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("MINUTE", args, 1, 1)?;
    let v = ctx.eval_expr(&args[0])?;
    match to_serial(&v, ctx.date_system()) {
        Ok(serial) => match serial_time(serial, ctx.date_system()) {
            Some((_, minute, _)) => Ok(CellValue::Number(minute as f64)),
            None => Ok(no_date_error(&v, ctx.date_system())),
        },
        Err(e) => Ok(e),
    }
}

/// SECOND(serial_number) - extracts the second from a datetime serial.
pub fn fn_second(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("SECOND", args, 1, 1)?;
    let v = ctx.eval_expr(&args[0])?;
    match to_serial(&v, ctx.date_system()) {
        Ok(serial) => match serial_time(serial, ctx.date_system()) {
            Some((_, _, second)) => Ok(CellValue::Number(second as f64)),
            None => Ok(no_date_error(&v, ctx.date_system())),
        },
        Err(e) => Ok(e),
    }
}

/// DATEDIF(start_date, end_date, unit) - difference between two dates.
pub fn fn_datedif(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("DATEDIF", args, 3, 3)?;
    let v1 = ctx.eval_expr(&args[0])?;
    let v2 = ctx.eval_expr(&args[1])?;
    let unit = coerce_to_string(&ctx.eval_expr(&args[2])?).to_ascii_uppercase();

    let system = ctx.date_system();
    let s1 = match to_serial(&v1, system) {
        Ok(n) => n,
        Err(e) => return Ok(e),
    };
    let s2 = match to_serial(&v2, system) {
        Ok(n) => n,
        Err(e) => return Ok(e),
    };
    if s1 > s2 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }

    let Some(d1) = serial_day(s1, system) else {
        return Ok(no_date_error(&v1, system));
    };
    let Some(d2) = serial_day(s2, system) else {
        return Ok(no_date_error(&v2, system));
    };

    let result = match unit.as_str() {
        "Y" => {
            let mut years = d2.year - d1.year;
            if (d2.month, d2.day) < (d1.month, d1.day) {
                years -= 1;
            }
            years as f64
        }
        "M" => {
            let mut months = (d2.year - d1.year) * 12 + d2.month as i32 - d1.month as i32;
            if d2.day < d1.day {
                months -= 1;
            }
            months as f64
        }
        "D" => s2.floor() - s1.floor(),
        "YM" => {
            let mut months = d2.month as i32 - d1.month as i32;
            if d2.day < d1.day {
                months -= 1;
            }
            if months < 0 {
                months += 12;
            }
            months as f64
        }
        "YD" => {
            // The latest anniversary of the start that is not after the end.
            let end = s2.floor();
            let anniversary = |year| {
                let day = d1.day.min(last_serial_day(year, d1.month, system));
                month_day_serial(year, d1.month, day, system).filter(|serial| *serial <= end)
            };
            match anniversary(d2.year).or_else(|| anniversary(d2.year - 1)) {
                Some(serial) => end - serial,
                None => return Ok(CellValue::Error("#VALUE!".to_string())),
            }
        }
        "MD" => {
            let mut days = d2.day as i32 - d1.day as i32;
            if days < 0 {
                let prev_month_end = if d2.month == 1 {
                    31
                } else {
                    last_serial_day(d2.year, d2.month - 1, system)
                };
                days += prev_month_end as i32;
            }
            days as f64
        }
        _ => return Ok(CellValue::Error("#NUM!".to_string())),
    };
    Ok(CellValue::Number(result))
}

/// EDATE(start_date, months) - date that is N months before/after start_date.
///
/// `months` is truncated toward zero. Serial 0 is 1900-01-00, as in Excel,
/// or 1904-01-01 in the 1904 system.
/// A negative or post-9999 start, a non-finite month count, one outside the
/// `i32` range, or a result month before 1900-01 or after 9999-12 returns
/// `#NUM!`. In the 1904 system a result before 1904 is a negative serial.
pub fn fn_edate(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("EDATE", args, 2, 2)?;
    let v = ctx.eval_expr(&args[0])?;
    let months = ctx.eval_number(&args[1])?;
    let Some(months) = checked_trunc_i32(months) else {
        return Ok(num_error());
    };
    let serial = match to_serial(&v, ctx.date_system()) {
        Ok(n) => n,
        Err(e) => return Ok(e),
    };
    let Some(SerialDay {
        year, month, day, ..
    }) = serial_day(serial, ctx.date_system())
    else {
        return Ok(num_error());
    };
    let result = shift_month(year, month, i64::from(months)).and_then(|(year, month)| {
        month_day_serial(
            year,
            month,
            day.min(last_day_of_month(year, month)),
            ctx.date_system(),
        )
    });
    match result {
        Some(serial) => Ok(CellValue::Date(serial)),
        None => Ok(num_error()),
    }
}

/// EOMONTH(start_date, months) - last day of the month N months away.
///
/// Uses the same start and month-count domains as EDATE and returns `#NUM!`
/// outside them.
pub fn fn_eomonth(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("EOMONTH", args, 2, 2)?;
    let v = ctx.eval_expr(&args[0])?;
    let months = ctx.eval_number(&args[1])?;
    let Some(months) = checked_trunc_i32(months) else {
        return Ok(num_error());
    };
    let serial = match to_serial(&v, ctx.date_system()) {
        Ok(n) => n,
        Err(e) => return Ok(e),
    };
    let Some(SerialDay { year, month, .. }) = serial_day(serial, ctx.date_system()) else {
        return Ok(num_error());
    };
    let result = shift_month(year, month, i64::from(months)).and_then(|(year, month)| {
        month_day_serial(
            year,
            month,
            last_day_of_month(year, month),
            ctx.date_system(),
        )
    });
    match result {
        Some(serial) => Ok(CellValue::Date(serial)),
        None => Ok(num_error()),
    }
}

/// DATEVALUE(date_text) - converts a date string to a serial number.
pub fn fn_datevalue(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("DATEVALUE", args, 1, 1)?;
    let text = coerce_to_string(&ctx.eval_expr(&args[0])?);
    match text_date_time(&text, ctx.date_system()) {
        Some(serial) => Ok(CellValue::Date(serial.floor())),
        None => Ok(CellValue::Error("#VALUE!".to_string())),
    }
}

/// WEEKDAY(serial_number, \[return_type\]) - day of the week.
///
/// Return type 1 (or omitted) counts from Sunday = 1, 2 from Monday = 1, 3
/// from Monday = 0, and 11 to 17 from Monday = 1 to Sunday = 1.
pub fn fn_weekday(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("WEEKDAY", args, 1, 2)?;
    let v = ctx.eval_expr(&args[0])?;
    let return_type = if args.len() > 1 {
        let value = ctx.eval_number(&args[1])?;
        let Some(return_type) = checked_trunc_i32(value) else {
            return Ok(num_error());
        };
        return_type
    } else {
        1
    };
    let serial = match to_serial(&v, ctx.date_system()) {
        Ok(n) => n,
        Err(e) => return Ok(e),
    };
    let weekday_num = match rounded_serial_day(serial, ctx.date_system()) {
        Some(day) => day.weekday, // Mon=0 .. Sun=6
        None => return Ok(no_date_error(&v, ctx.date_system())),
    };
    let result = match return_type {
        1 => ((weekday_num + 1) % 7) + 1, // Sun=1, Mon=2, ..., Sat=7
        2 => weekday_num + 1,             // Mon=1, ..., Sun=7
        3 => weekday_num,                 // Mon=0, ..., Sun=6
        _ => match week_start(return_type) {
            Some(start) => (weekday_num + 7 - start) % 7 + 1,
            None => return Ok(num_error()),
        },
    };
    Ok(CellValue::Number(result as f64))
}

/// WEEKNUM(serial_number, \[return_type\]) - week number of the year.
///
/// Week 1 holds January 1. Weeks begin on Sunday for return type 1 (or
/// omitted), on Monday for 2, and on Monday to Sunday for 11 to 17. Return
/// type 21 gives the ISO 8601 week, where week 1 holds the year's first
/// Thursday.
pub fn fn_weeknum(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("WEEKNUM", args, 1, 2)?;
    let v = ctx.eval_expr(&args[0])?;
    let return_type = if args.len() > 1 {
        let value = ctx.eval_number(&args[1])?;
        let Some(return_type) = checked_trunc_i32(value) else {
            return Ok(num_error());
        };
        return_type
    } else {
        1
    };
    let serial = match to_serial(&v, ctx.date_system()) {
        Ok(n) => n,
        Err(e) => return Ok(e),
    };
    let serial = carry_midnight(serial);
    let Some(day) = serial_day(serial, ctx.date_system()) else {
        return Ok(no_date_error(&v, ctx.date_system()));
    };
    // The 1900 serials count the days of both systems.
    let calendar = DateSystem::V1900;
    let serial = ctx.date_system().api_serial(serial.floor());
    let first_of = |year| month_day_serial(year, 1, 1, calendar);
    let week = if return_type == 21 {
        // The week belongs to the year of its Thursday. The Thursday before
        // serial 1 is 1899-12-29.
        let thursday = serial + 3.0 - f64::from(day.weekday);
        match calendar.day(thursday) {
            Some(day) => first_of(day.year).map(|first| (thursday - first).div_euclid(7.0) + 1.0),
            None => Some(52.0),
        }
    } else {
        let start = match return_type {
            1 => 6, // Sunday
            2 => 0, // Monday
            _ => match week_start(return_type) {
                Some(start) => start,
                None => return Ok(num_error()),
            },
        };
        first_of(day.year).and_then(|first| {
            let before = (calendar.day(first)?.weekday + 7 - start) % 7;
            // Serial 0 lies in the week before the one of 1900-01-01 when
            // that day starts a week.
            Some((serial - first + f64::from(before)).div_euclid(7.0) + 1.0)
        })
    };
    Ok(week.map_or_else(num_error, CellValue::Number))
}

/// NETWORKDAYS(start_date, end_date, \[holidays\]) - working days between two dates.
pub fn fn_networkdays(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("NETWORKDAYS", args, 2, 3)?;
    let system = ctx.date_system();
    let d1 = match start_or_end_serial(&ctx.eval_expr(&args[0])?, system, networkday_serial) {
        Ok(date) => date,
        Err(error) => return Ok(error),
    };
    let d2 = match start_or_end_serial(&ctx.eval_expr(&args[1])?, system, networkday_serial) {
        Ok(date) => date,
        Err(error) => return Ok(error),
    };
    let holidays = match holiday_serials(args, ctx, networkday_serial)? {
        Ok(holidays) => holidays,
        Err(error) => return Ok(error),
    };

    let (start, end, sign) = if d1 <= d2 {
        (d1, d2, 1i32)
    } else {
        (d2, d1, -1i32)
    };

    let first = holidays.partition_point(|date| *date < start);
    let past_end = holidays.partition_point(|date| *date <= end);
    let holiday_count = i64::try_from(past_end - first).unwrap_or(i64::MAX);
    let count = weekday_count(start, end).saturating_sub(holiday_count);
    Ok(CellValue::Number((count * i64::from(sign)) as f64))
}

/// WORKDAY(start_date, days, \[holidays\]) - date after N working days.
///
/// Weekdays follow Excel's serial calendar, where serial 0 of the 1900 system
/// is a Saturday and serial 60 (1900-02-29) is a Wednesday. `days` is
/// truncated toward zero;
/// a negative or post-9999 start or holiday, a non-finite day count, or a
/// result outside the Excel date range returns `#NUM!`. Holidays are sorted
/// once and walked with a monotone cursor, and the walk is charged as
/// evaluation work before it runs.
pub fn fn_workday(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("WORKDAY", args, 2, 3)?;
    let system = ctx.date_system();
    let start = match start_or_end_serial(&ctx.eval_expr(&args[0])?, system, workday_serial) {
        Ok(serial) => serial,
        Err(error) => return Ok(error),
    };
    let days = ctx.eval_number(&args[1])?;
    let Some(days) = checked_trunc_i64(days, i64::MIN, i64::MAX) else {
        return Ok(num_error());
    };
    let holidays = match holiday_serials(args, ctx, workday_serial)? {
        Ok(holidays) => holidays,
        Err(error) => return Ok(error),
    };
    if days == 0 {
        return Ok(CellValue::Date(system.stored_serial(start as f64)));
    }
    let direction = if days >= 0 { 1 } else { -1 };
    let Some(mut current) = add_serial_weekdays(start, days.unsigned_abs(), direction) else {
        return Ok(num_error());
    };
    // Each holiday between start and the running result pushes the result
    // one working day further. Holidays are distinct weekdays, so a single
    // ordered pass is exact.
    let pending: Box<dyn Iterator<Item = &i64>> = if direction > 0 {
        let first = holidays.partition_point(|serial| *serial <= start);
        ctx.charge_evaluation_work(u64::try_from(holidays.len() - first).unwrap_or(u64::MAX))?;
        Box::new(holidays[first..].iter())
    } else {
        let past_last = holidays.partition_point(|serial| *serial < start);
        ctx.charge_evaluation_work(u64::try_from(past_last).unwrap_or(u64::MAX))?;
        Box::new(holidays[..past_last].iter().rev())
    };
    for holiday in pending {
        let reached = if direction > 0 {
            *holiday <= current
        } else {
            *holiday >= current
        };
        if !reached {
            break;
        }
        let Some(next) = add_serial_weekdays(current, 1, direction) else {
            return Ok(num_error());
        };
        current = next;
    }
    let first = match system {
        DateSystem::V1900 => 1,
        DateSystem::V1904 => DateSystem::OFFSET_DAYS as i64,
    };
    if (first..MAX_DATE_SERIAL_EXCLUSIVE as i64).contains(&current) {
        Ok(CellValue::Date(system.stored_serial(current as f64)))
    } else {
        Ok(num_error())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::cell::date_to_serial;
    use crate::formula::eval::{evaluate, CellSnapshot};
    use crate::formula::parser::parse_formula;

    fn eval(formula: &str) -> CellValue {
        let snap = CellSnapshot::new("Sheet1".to_string());
        let expr = parse_formula(formula).unwrap();
        evaluate(&expr, &snap).unwrap()
    }

    fn eval_with_data(formula: &str, data: &[(&str, u32, u32, CellValue)]) -> CellValue {
        let mut snap = CellSnapshot::new("Sheet1".to_string());
        for (sheet, col, row, value) in data {
            snap.set_cell(sheet, *col, *row, value.clone());
        }
        let expr = parse_formula(formula).unwrap();
        evaluate(&expr, &snap).unwrap()
    }

    #[test]
    fn test_date_basic() {
        let result = eval("DATE(2024,1,15)");
        let expected = date_to_serial(jiff::civil::date(2024, 1, 15));
        assert_eq!(result, CellValue::Date(expected));
    }

    #[test]
    fn test_date_month_overflow() {
        let result = eval("DATE(2024,13,1)");
        let expected = date_to_serial(jiff::civil::date(2025, 1, 1));
        assert_eq!(result, CellValue::Date(expected));
    }

    #[test]
    fn test_date_results_from_serial_0_through_9999() {
        // Excel returns #NUM! for a date before serial 0 (1900-01-00) or
        // after 9999-12-31.
        let num = CellValue::Error("#NUM!".to_string());
        for (formula, expected) in [
            ("DATE(9999,13,0)", CellValue::Date(2_958_465.0)),
            ("DATE(9999,12,32)", num.clone()),
            ("DATE(1900,1,0)", CellValue::Date(0.0)),
            ("DATE(0,1,0)", CellValue::Date(0.0)),
            ("DATE(1900,1,1)", CellValue::Date(1.0)),
            ("DATE(1900,1,0.9)", CellValue::Date(0.0)),
            ("DATE(1900,1,-0.9)", CellValue::Date(0.0)),
            ("DATE(1900,1,-1)", num.clone()),
            ("DATE(1900,1,-5)", num.clone()),
            ("DATE(1900,0,31)", CellValue::Date(0.0)),
            ("DATE(1900,0,30)", num.clone()),
            ("DATE(1900,2,28)", CellValue::Date(59.0)),
            ("DATE(1900,3,1)", CellValue::Date(61.0)),
            ("DATE(1900,-142787,1)", num.clone()),
            ("DATE(9999,-120000,1)", num.clone()),
            ("DATE(0,-3168515,1)", num.clone()),
            ("DATE(0,-3168527,1)", num.clone()),
            ("DATE(1900,1,-96439785)", CellValue::Date(32_767.0)),
            ("DATE(1900,4800001,-146096999)", num.clone()),
            ("DATE(1900,-4799999,146097001)", num),
            ("DATE(2024,1,-2147483648)", CellValue::Date(78_058.0)),
        ] {
            assert_eq!(eval(formula), expected, "{formula}");
        }
    }

    #[test]
    fn date_text_outside_1900_through_9999_is_no_date() {
        let value_error = CellValue::Error("#VALUE!".to_string());
        for formula in [
            "DATEVALUE(\"+10000-01-01\")",
            "DATEVALUE(\"6/1/+10000\")",
            "DATEVALUE(\"+262142-12-31\")",
            "DATEVALUE(\"-262143-01-01\")",
            "DATEVALUE(\"1899-12-31\")",
            "DATEVALUE(\"6/1/24\")",
            "EDATE(\"+10000-01-01\",0)",
            "EOMONTH(\"+10000-01-01\",0)",
            "WORKDAY(\"+10000-01-01\",1)",
            "YEAR(\"+10000-01-01\")",
            "NETWORKDAYS(\"+10000-01-01\",1)",
        ] {
            assert_eq!(eval(formula), value_error, "{formula}");
        }
    }

    #[test]
    fn today_and_now_use_the_local_date_and_time_of_the_clock() {
        use crate::test_clock::with_clock;
        use std::time::{Duration, SystemTime};
        // Every instant is a multiple of 100 ns, the Windows clock resolution.
        // 2024-06-15T20:00:00Z is 05:00 on June 16 at UTC+09:00 and 10:00 on
        // June 15 at UTC-10:00.
        let evening = SystemTime::UNIX_EPOCH + Duration::from_secs(1_718_481_600);
        // 1969-12-31T23:59:59.5Z, before the Unix epoch.
        let before_epoch = SystemTime::UNIX_EPOCH - Duration::from_millis(500);
        // 9999-12-30T22:00:00.9999999Z, the latest instant jiff represents
        // that the Windows clock can report.
        let last = SystemTime::UNIX_EPOCH + Duration::new(253_402_207_200, 999_999_900);
        // Serials of the local date and of the local date and time.
        for (instant, offset, today, now) in [
            // 2024-06-16T05:00:00
            (evening, 9, 45_459.0, 45_459.208_333_333_336),
            // 2024-06-15T10:00:00
            (evening, -10, 45_458.0, 45_458.416_666_666_664),
            // 2024-06-15T20:00:00
            (evening, 0, 45_458.0, 45_458.833_333_333_336),
            // 1970-01-01T08:59:59
            (before_epoch, 9, 25_569.0, 25_569.374_988_425_927),
            // 1969-12-31T23:59:59
            (before_epoch, 0, 25_568.0, 25_568.999_988_425_927),
            // 9999-12-30T22:00:00
            (last, 0, 2_958_464.0, 2_958_464.916_666_666_5),
            // 9999-12-31T12:00:00
            (last, 14, 2_958_465.0, 2_958_465.5),
        ] {
            let zone = TimeZone::fixed(jiff::tz::offset(offset));
            let actual = with_clock(instant, zone, || (eval("TODAY()"), eval("NOW()")));
            assert_eq!(
                actual,
                (CellValue::Date(today), CellValue::Date(now)),
                "{instant:?} at {offset}"
            );
        }
    }

    #[test]
    fn today_and_now_return_num_for_clocks_outside_the_jiff_range() {
        use crate::test_clock::with_clock;
        use std::time::{Duration, SystemTime};
        let num = CellValue::Error("#NUM!".to_string());
        let late = SystemTime::UNIX_EPOCH
            .checked_add(Duration::from_secs(253_402_207_201))
            .expect("every supported platform represents clocks after 9999");
        let mut instants = vec![late];
        let first = jiff::Timestamp::MIN.as_second().unsigned_abs();
        match SystemTime::UNIX_EPOCH.checked_sub(Duration::from_secs(first + 1)) {
            Some(early) => instants.push(early),
            // Windows clocks start in 1601 and cannot be that early.
            None => assert_eq!(std::env::consts::OS, "windows"),
        }
        for instant in instants {
            for offset in [0, 14, -12] {
                let zone = TimeZone::fixed(jiff::tz::offset(offset));
                let (today, now) = with_clock(instant, zone, || (eval("TODAY()"), eval("NOW()")));
                assert_eq!(today, num, "{instant:?} at {offset}");
                assert_eq!(now, num, "{instant:?} at {offset}");
            }
        }
    }

    #[test]
    fn today_and_now_take_the_instant_from_the_system_clock_and_the_zone_from_the_system_zone() {
        use crate::test_clock::{with_instant, with_zone};
        use std::time::{Duration, SystemTime};
        // The test doubles stand in for `SystemTime::now()` and
        // `TimeZone::system()` separately. Each instant appears with two
        // zones and each zone with two instants, so results taken from the
        // real clock, the host zone, or a fixed zone such as UTC cannot match
        // every case.
        // 2024-06-15T20:00:00Z and 2001-09-09T01:46:40Z.
        let june = SystemTime::UNIX_EPOCH + Duration::from_secs(1_718_481_600);
        let september = SystemTime::UNIX_EPOCH + Duration::from_secs(1_000_000_000);
        let plus_0545 = jiff::tz::Offset::from_seconds(5 * 3600 + 45 * 60).unwrap();
        let minus_0930 = jiff::tz::Offset::from_seconds(-(9 * 3600 + 30 * 60)).unwrap();
        for (instant, offset, today, now) in [
            // 2024-06-16T01:45:00
            (june, plus_0545, 45_459.0, 45_459.072_916_666_664),
            // 2024-06-15T10:30:00
            (june, minus_0930, 45_458.0, 45_458.437_5),
            // 2001-09-09T07:31:40
            (september, plus_0545, 37_143.0, 37_143.313_657_407_41),
            // 2001-09-08T16:16:40
            (september, minus_0930, 37_142.0, 37_142.678_240_740_74),
        ] {
            let actual = with_zone(TimeZone::fixed(offset), || {
                with_instant(instant, || (eval("TODAY()"), eval("NOW()")))
            });
            assert_eq!(
                actual,
                (CellValue::Date(today), CellValue::Date(now)),
                "{instant:?} at {offset}"
            );
        }
    }

    #[test]
    fn test_year() {
        assert_eq!(eval("YEAR(DATE(2024,6,15))"), CellValue::Number(2024.0));
    }

    #[test]
    fn test_month() {
        assert_eq!(eval("MONTH(DATE(2024,6,15))"), CellValue::Number(6.0));
    }

    #[test]
    fn test_day() {
        assert_eq!(eval("DAY(DATE(2024,6,15))"), CellValue::Number(15.0));
    }

    #[test]
    fn test_hour() {
        // Serial 36526.5 = 2000-01-01 12:00:00
        assert_eq!(eval("HOUR(36526.5)"), CellValue::Number(12.0));
    }

    #[test]
    fn test_minute() {
        // 36526 + 14*3600 + 30*60 = time fraction
        // 14:30 = (14*3600 + 30*60) / 86400 = 52200/86400 = 0.604166...
        let serial = 36526.0 + 52200.0 / 86400.0;
        let formula = format!("MINUTE({serial})");
        assert_eq!(eval(&formula), CellValue::Number(30.0));
    }

    #[test]
    fn test_second() {
        // 36526 + 14*3600 + 30*60 + 45 = time fraction
        let serial = 36526.0 + (14.0 * 3600.0 + 30.0 * 60.0 + 45.0) / 86400.0;
        let formula = format!("SECOND({serial})");
        assert_eq!(eval(&formula), CellValue::Number(45.0));
    }

    #[test]
    fn test_datedif_years() {
        assert_eq!(
            eval("DATEDIF(DATE(2020,1,1),DATE(2024,6,15),\"Y\")"),
            CellValue::Number(4.0)
        );
    }

    #[test]
    fn test_datedif_months() {
        assert_eq!(
            eval("DATEDIF(DATE(2024,1,1),DATE(2024,6,15),\"M\")"),
            CellValue::Number(5.0)
        );
    }

    #[test]
    fn test_datedif_days() {
        assert_eq!(
            eval("DATEDIF(DATE(2024,1,1),DATE(2024,1,31),\"D\")"),
            CellValue::Number(30.0)
        );
    }

    #[test]
    fn test_edate() {
        let result = eval("EDATE(DATE(2024,1,31),1)");
        let expected = date_to_serial(jiff::civil::date(2024, 2, 29));
        assert_eq!(result, CellValue::Date(expected));
    }

    #[test]
    fn test_eomonth() {
        let result = eval("EOMONTH(DATE(2024,1,15),1)");
        let expected = date_to_serial(jiff::civil::date(2024, 2, 29));
        assert_eq!(result, CellValue::Date(expected));
    }

    #[test]
    fn test_datevalue() {
        let result = eval(r#"DATEVALUE("2024-06-15")"#);
        let expected = date_to_serial(jiff::civil::date(2024, 6, 15));
        assert_eq!(result, CellValue::Date(expected));
    }

    #[test]
    fn test_weekday_type1() {
        // 2024-01-15 is a Monday
        assert_eq!(eval("WEEKDAY(DATE(2024,1,15),1)"), CellValue::Number(2.0));
    }

    #[test]
    fn test_weekday_type2() {
        // Monday = 1 in type 2
        assert_eq!(eval("WEEKDAY(DATE(2024,1,15),2)"), CellValue::Number(1.0));
    }

    #[test]
    fn test_weeknum() {
        // 2024-01-15 is in week 3 (Sunday-based)
        assert_eq!(eval("WEEKNUM(DATE(2024,1,15),1)"), CellValue::Number(3.0));
    }

    #[test]
    fn test_networkdays() {
        // Jan 1 2024 (Mon) to Jan 5 2024 (Fri) = 5 working days
        assert_eq!(
            eval("NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,5))"),
            CellValue::Number(5.0)
        );
    }

    #[test]
    fn test_workday() {
        // Start on Fri Jan 5 2024, add 1 workday = Mon Jan 8 2024
        let result = eval("WORKDAY(DATE(2024,1,5),1)");
        let expected = date_to_serial(jiff::civil::date(2024, 1, 8));
        assert_eq!(result, CellValue::Date(expected));
    }

    #[test]
    fn networkdays_excludes_range_holidays_once_and_preserves_reverse_sign() {
        let holidays = [
            (
                "Sheet1",
                1,
                1,
                CellValue::Date(date_to_serial(jiff::civil::date(2024, 1, 1))),
            ),
            (
                "Sheet1",
                1,
                2,
                CellValue::Date(date_to_serial(jiff::civil::date(2024, 1, 1))),
            ),
            (
                "Sheet1",
                1,
                3,
                CellValue::Date(date_to_serial(jiff::civil::date(2024, 1, 6))),
            ),
        ];
        assert_eq!(
            eval_with_data(
                "NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,7),A1:A3)",
                &holidays
            ),
            CellValue::Number(4.0)
        );
        assert_eq!(
            eval_with_data(
                "NETWORKDAYS(DATE(2024,1,7),DATE(2024,1,1),A1:A3)",
                &holidays
            ),
            CellValue::Number(-4.0)
        );
    }

    #[test]
    fn workday_skips_scalar_and_range_holidays_in_both_directions() {
        assert_eq!(
            eval("WORKDAY(DATE(2024,1,5),1,DATE(2024,1,8))"),
            CellValue::Date(date_to_serial(jiff::civil::date(2024, 1, 9)))
        );
        let holidays = [
            (
                "Sheet1",
                1,
                1,
                CellValue::Date(date_to_serial(jiff::civil::date(2024, 1, 8))),
            ),
            (
                "Sheet1",
                1,
                2,
                CellValue::Date(date_to_serial(jiff::civil::date(2024, 1, 8))),
            ),
            (
                "Sheet1",
                1,
                3,
                CellValue::Date(date_to_serial(jiff::civil::date(2024, 1, 7))),
            ),
        ];
        assert_eq!(
            eval_with_data("WORKDAY(DATE(2024,1,9),-1,A1:A3)", &holidays),
            CellValue::Date(date_to_serial(jiff::civil::date(2024, 1, 5)))
        );
    }

    #[test]
    fn workday_functions_propagate_holiday_errors_and_reject_invalid_dates() {
        let errors = [("Sheet1", 1, 1, CellValue::Error("#N/A".to_string()))];
        assert_eq!(
            eval_with_data("NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,5),A1)", &errors),
            CellValue::Error("#N/A".to_string())
        );
        assert_eq!(
            eval_with_data("WORKDAY(DATE(2024,1,5),1,A1)", &errors),
            CellValue::Error("#N/A".to_string())
        );
        assert_eq!(
            eval("NETWORKDAYS(0,DATE(2024,1,5))"),
            CellValue::Number(32_355.0)
        );
        assert_eq!(
            eval("NETWORKDAYS(-1,DATE(2024,1,5))"),
            CellValue::Error("#NUM!".to_string())
        );
        assert_eq!(eval("WORKDAY(0,1)"), CellValue::Date(2.0));
        assert_eq!(eval("WORKDAY(-1,1)"), CellValue::Error("#NUM!".to_string()));
    }
}
