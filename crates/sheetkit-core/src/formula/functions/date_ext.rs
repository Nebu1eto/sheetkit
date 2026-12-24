//! Date functions beyond the basic ones: DAYS360, YEARFRAC, and others.
//!
//! The rules for the ends of months, for the order in which arguments are
//! checked, and for unusual arguments reproduce results that were measured in
//! Excel.

use crate::cell::CellValue;
use crate::date_serial::{carry_midnight, DateSystem, SerialDay};
use crate::error::{Error, Result};
use crate::formula::ast::Expr;
use crate::formula::eval::{coerce_to_bool, coerce_to_string, ErrorArguments, Evaluator};
use crate::formula::functions::conversion::{checked_trunc_i32, snapped_floor, text_date_time};
use crate::formula::functions::date_time::{last_day_of_month, month_day_serial, serial_day};
use crate::formula::functions::table::{gives_array, takes, Builtin, Parameter, Unions};
use crate::formula::functions::{check_arg_count, range_arg};
use crate::formula::value::{Mode, Reference, Value};

/// The function `name` of this family, given in uppercase and without a
/// prefix.
pub(super) fn lookup(name: &str) -> Option<Builtin> {
    use Parameter::{Cells, NoReference, Value};
    const WORKING_DAYS: &[Parameter] = &[NoReference, NoReference, Value, Cells];
    Some(match name {
        "DAYS" => takes(fn_days, &[Value, Value]),
        "DAYS360" => takes(fn_days360, &[Value, Value, Value]),
        "ISOWEEKNUM" => takes(fn_isoweeknum, &[Value]),
        "NETWORKDAYS.INTL" => gives_array(networkdays_intl, WORKING_DAYS, &[])
            .errors(ErrorArguments::Receive)
            .unions(Unions::Error("#VALUE!")),
        "TIME" => takes(fn_time, &[Value, Value, Value]),
        "TIMEVALUE" => takes(fn_timevalue, &[Value]),
        "WORKDAY.INTL" => takes(fn_workday_intl, WORKING_DAYS)
            .errors(ErrorArguments::Receive)
            .unions(Unions::Error("#VALUE!")),
        "YEARFRAC" => takes(fn_yearfrac, &[NoReference, NoReference, NoReference]),
        _ => return None,
    })
}

const SECONDS_PER_DAY: f64 = 86_400.0;
/// The serial of 9999-12-31 in the 1900 system.
const LAST_SERIAL: i64 = 2_958_465;

fn failure(code: &str) -> Error {
    Error::FormulaError(code.to_string())
}

fn num_error() -> Error {
    failure("#NUM!")
}

// Days

/// A day of Excel's calendar, numbered as in the 1900 date system.
#[derive(Clone, Copy)]
struct Day {
    serial: i64,
    year: i32,
    month: u32,
    day: u32,
}

impl Day {
    /// The day of `serial` in `system`, whose time does not count, or #NUM!
    /// outside its calendar.
    fn of(serial: f64, system: DateSystem) -> Result<Self> {
        let SerialDay {
            year, month, day, ..
        } = serial_day(serial, system).ok_or_else(num_error)?;
        Ok(Self {
            serial: system.api_serial(serial.floor()) as i64,
            year,
            month,
            day,
        })
    }

    /// Whether this is the last day of February in the real calendar, which has
    /// no 1900-02-29.
    fn is_february_end(self) -> bool {
        self.month == 2 && self.day == last_day_of_month(self.year, 2)
    }

    /// Days up to `end` with months of 30 days, when the two dates are on the
    /// days `start_day` and `end_day` of their months.
    fn months_of_30(self, end: Self, start_day: u32, end_day: u32) -> i64 {
        (i64::from(end.year) - i64::from(self.year)) * 360
            + (i64::from(end.month) - i64::from(self.month)) * 30
            + i64::from(end_day)
            - i64::from(start_day)
    }

    /// Days up to `end` with months of 30 days, as in Europe.
    fn european_days(self, end: Self) -> i64 {
        self.months_of_30(end, self.day.min(30), end.day.min(30))
    }
}

/// The number of the argument `arg` of an Analysis ToolPak function, which takes
/// no logical value and gives #N/A for an omitted one.
pub(super) fn tool_pak_number(arg: &Expr, ctx: &mut Evaluator) -> Result<f64> {
    if matches!(arg, Expr::Missing) {
        return Err(failure("#N/A"));
    }
    let value = ctx.eval_expr(arg)?;
    number_not_logical(&value, ctx)
}

/// The number of `value`, but #VALUE! for a logical value.
fn number_not_logical(value: &CellValue, ctx: &Evaluator) -> Result<f64> {
    match value {
        CellValue::Bool(_) => Err(failure("#VALUE!")),
        value => ctx.number(value),
    }
}

/// DAYS(end_date, start_date) - days from one date to another.
///
/// The times do not count. A date outside the calendar is #NUM!.
fn fn_days(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("DAYS", args, 2, 2)?;
    let end = ctx.eval_expr(&args[0])?;
    let start = ctx.eval_expr(&args[1])?;
    let end = Day::of(ctx.number(&end)?, ctx.date_system())?;
    let start = Day::of(ctx.number(&start)?, ctx.date_system())?;
    Ok(CellValue::Number((end.serial - start.serial) as f64))
}

/// DAYS360(start_date, end_date, \[method\]) - days between two dates with
/// months of 30 days, as in the United States or, if `method` is TRUE, as in
/// Europe.
///
/// In the United States a start on the last day of February or on day 31 counts
/// as day 30. An end on day 31 counts as day 30 after a start on day 30, and as
/// the first day of the next month after any other. A date outside the calendar
/// once its time is rounded to the second is #NUM!.
fn fn_days360(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("DAYS360", args, 2, 3)?;
    let system = ctx.date_system();
    let start = ctx.eval_number(&args[0])?;
    let end = ctx.eval_number(&args[1])?;
    let european = match args.get(2) {
        Some(method) => coerce_to_bool(&ctx.eval_expr(method)?)?,
        None => false,
    };
    let start = Day::of(carry_midnight(start), system)?;
    let end = Day::of(carry_midnight(end), system)?;
    let days = if european {
        start.european_days(end)
    } else {
        // Unlike in YEARFRAC, February 1900 has its 29 days of the serials.
        let last_of_february = match start.year {
            1900 => 29,
            year => last_day_of_month(year, 2),
        };
        let start_day = if start.month == 2 && start.day == last_of_february {
            30
        } else {
            start.day.min(30)
        };
        let end_day = if start_day == 30 {
            end.day.min(30)
        } else {
            end.day
        };
        start.months_of_30(end, start_day, end_day)
    };
    Ok(CellValue::Number(days as f64))
}

fn is_leap_year(year: i32) -> bool {
    last_day_of_month(year, 2) == 29
}

/// Days in a year for the basis 1 (actual/actual) of YEARFRAC.
///
/// Up to a year apart it is 366 when a 29 February lies between the dates or
/// when both are in one leap year, and otherwise 365. Dates further apart take
/// the average over the years from the first to the last.
fn average_year(start: Day, end: Day) -> f64 {
    let (from, to) = ((start.month, start.day), (end.month, end.day));
    let has_leap_day = if start.year == end.year {
        is_leap_year(start.year)
    } else if end.year == start.year + 1 && from >= to {
        is_leap_year(start.year) && from <= (2, 29) || is_leap_year(end.year) && to >= (2, 29)
    } else {
        let leap_years_to = |year: i32| year / 4 - year / 100 + year / 400;
        let leap_years = leap_years_to(end.year) - leap_years_to(start.year - 1);
        let years = end.year - start.year + 1;
        return f64::from(years * 365 + leap_years) / f64::from(years);
    };
    if has_leap_day {
        366.0
    } else {
        365.0
    }
}

/// YEARFRAC(start_date, end_date, \[basis\]) - the part of a year between two
/// dates, which may come in either order.
///
/// The basis is rounded down: 0 (or omitted) counts months of 30 days as in the
/// United States, 1 the real days and years, 2 real days in years of 360 days, 3
/// real days in years of 365, and 4 months of 30 days as in Europe. Any other
/// basis, and a date outside the calendar, is #NUM!. The basis is checked first.
fn fn_yearfrac(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("YEARFRAC", args, 2, 3)?;
    let system = ctx.date_system();
    let basis = match args.get(2) {
        None | Some(Expr::Missing) => 0.0,
        Some(basis) => tool_pak_number(basis, ctx)?.floor(),
    };
    let basis = checked_trunc_i32(basis)
        .filter(|basis| (0..=4).contains(basis))
        .ok_or_else(num_error)?;
    let start = Day::of(tool_pak_number(&args[0], ctx)?, system)?;
    let end = Day::of(tool_pak_number(&args[1], ctx)?, system)?;
    let (start, end) = if start.serial <= end.serial {
        (start, end)
    } else {
        (end, start)
    };
    let days = (end.serial - start.serial) as f64;
    let years = match basis {
        0 => {
            // Unlike in DAYS360, an end on day 31 stays when the start is the
            // last day of February, and two last days of February are both day
            // 30.
            let is_february_end = start.is_february_end();
            let end_day = match end.day {
                31 if start.day >= 30 => 30,
                _ if is_february_end && end.is_february_end() => 30,
                day => day,
            };
            let start_day = if is_february_end {
                30
            } else {
                start.day.min(30)
            };
            start.months_of_30(end, start_day, end_day) as f64 / 360.0
        }
        1 => days / average_year(start, end),
        2 => days / 360.0,
        3 => days / 365.0,
        _ => start.european_days(end) as f64 / 360.0,
    };
    Ok(CellValue::Number(years))
}

/// ISOWEEKNUM(date) - the ISO 8601 week, where week 1 holds the year's first
/// Thursday and weeks begin on Monday.
///
/// The days of 1900 before its first Monday are in week 52. A date outside the
/// calendar is #NUM!.
fn fn_isoweeknum(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ISOWEEKNUM", args, 1, 1)?;
    let serial = ctx.eval_number(&args[0])?;
    let system = ctx.date_system();
    let day = serial_day(serial, system).ok_or_else(num_error)?;
    // The 1900 serials count the days of both systems.
    let calendar = DateSystem::V1900;
    let thursday = system.api_serial(serial.floor()) + 3.0 - f64::from(day.weekday);
    let week = match calendar.day(thursday) {
        Some(day) if thursday >= 1.0 => {
            let first = month_day_serial(day.year, 1, 1, calendar).ok_or_else(num_error)?;
            ((thursday - first) / 7.0).floor() + 1.0
        }
        _ => 52.0,
    };
    Ok(CellValue::Number(week))
}

// Times

/// TIME(hour, minute, second) - the part of a day that a time is.
///
/// The arguments are rounded down by [`snapped_floor`] and may be from -32768 to 32767. Whole days
/// are left out of the result. Other arguments and a time before midnight are
/// #NUM!.
fn fn_time(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("TIME", args, 3, 3)?;
    let mut fields = [0.0; 3];
    for (field, arg) in fields.iter_mut().zip(args) {
        *field = snapped_floor(ctx.eval_number(arg)?);
    }
    let [hours, minutes, seconds] = fields;
    let time = hours * 3600.0 + minutes * 60.0 + seconds;
    let is_in_range = |field: &f64| (-32768.0..=32767.0).contains(field);
    if time < 0.0 || !fields.iter().all(is_in_range) {
        return Err(num_error());
    }
    Ok(CellValue::Number((time / SECONDS_PER_DAY).fract()))
}

/// TIMEVALUE(time_text) - the time that a text spells, without its date and
/// without whole days.
///
/// Anything but text, also a number, is #VALUE!.
fn fn_timevalue(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("TIMEVALUE", args, 1, 1)?;
    let value = ctx.eval_expr(&args[0])?;
    let serial = match value {
        CellValue::String(_) | CellValue::RichString(_) => {
            text_date_time(&coerce_to_string(&value), ctx.date_system())
        }
        _ => None,
    };
    let serial = serial.ok_or_else(|| failure("#VALUE!"))?;
    Ok(CellValue::Number(serial.fract()))
}

// Working days

/// The days of the week without work, from Monday to Sunday.
#[derive(Clone, Copy)]
pub(super) struct Weekend([bool; 7]);

impl Weekend {
    /// Saturday and Sunday.
    pub(super) const DEFAULT: Self = Self([false, false, false, false, false, true, true]);

    /// The weekend that the argument `arg` selects. An argument that is an error
    /// value fails with `error_code` instead.
    ///
    /// A number is 1 to 7 for two days, from Saturday and Sunday to Friday and
    /// Saturday, or 11 to 17 for one day, from Sunday to Saturday. A text has
    /// seven characters from Monday to Sunday, 1 for a day without work.
    fn read(arg: Option<&Expr>, error_code: &str, ctx: &mut Evaluator) -> Result<Self> {
        let arg = match arg {
            None | Some(Expr::Missing) => return Ok(Self::DEFAULT),
            Some(arg) => arg,
        };
        let value = ctx.eval_intersected(arg)?;
        match &value {
            CellValue::Error(_) => Err(failure(error_code)),
            CellValue::String(_) | CellValue::RichString(_) => {
                Self::of_text(&coerce_to_string(&value)).ok_or_else(|| failure("#VALUE!"))
            }
            _ => checked_trunc_i32(ctx.number(&value)?)
                .and_then(Self::of_number)
                .ok_or_else(num_error),
        }
    }

    fn of_number(number: i32) -> Option<Self> {
        // The first free day, counted from Monday, and how many there are.
        let (first, count) = match number {
            1..=7 => (number + 4, 2),
            11..=17 => (number - 5, 1),
            _ => return None,
        };
        let mut days = [false; 7];
        for (day, free) in (0..).zip(&mut days) {
            *free = (day - first).rem_euclid(7) < count;
        }
        Some(Self(days))
    }

    fn of_text(text: &str) -> Option<Self> {
        let digits: &[u8; 7] = text.as_bytes().try_into().ok()?;
        let mut days = [false; 7];
        for (digit, free) in digits.iter().zip(&mut days) {
            *free = match digit {
                b'0' => false,
                b'1' => true,
                _ => return None,
            };
        }
        Some(Self(days))
    }

    /// Whether the day `serial` of the 1900 system, where 2 is a Monday, is a
    /// working day.
    fn is_workday(self, serial: i64) -> bool {
        let weekday = (serial - 2).rem_euclid(7);
        (0..).zip(self.0).any(|(day, free)| day == weekday && !free)
    }

    /// Working days in a week.
    fn week(self) -> i64 {
        self.0.into_iter().map(|free| i64::from(!free)).sum()
    }

    /// Working days from `start` to `end`, both included.
    fn count(self, start: i64, end: i64) -> i64 {
        let days = end - start + 1;
        let rest = (start..start + days % 7).filter(|&day| self.is_workday(day));
        days / 7 * self.week() + rest.count() as i64
    }

    /// The working day that lies `count` working days, at least one, after
    /// `serial`, or before it when `direction` is -1. `None` in a week without
    /// working days.
    fn step(self, serial: i64, count: i64, direction: i64) -> Option<i64> {
        let weeks = (count - 1).checked_div(self.week())?;
        let mut rest = count - weeks * self.week();
        let mut serial = serial.checked_add(weeks.checked_mul(7 * direction)?)?;
        while rest > 0 {
            serial = serial.checked_add(direction)?;
            rest -= i64::from(self.is_workday(serial));
        }
        Some(serial)
    }
}

/// [`tool_pak_number`] for the functions that receive the error values among
/// their arguments.
fn working_number(arg: &Expr, ctx: &mut Evaluator) -> Result<f64> {
    if matches!(arg, Expr::Missing) {
        return Err(failure("#N/A"));
    }
    match ctx.eval_expr(arg)? {
        CellValue::Error(code) => Err(failure(&code)),
        value => number_not_logical(&value, ctx),
    }
}

/// The holidays that an argument lists, as sorted 1900 serials without
/// repetitions. Blank cells do not count, and any other value without a date is
/// an error.
///
/// Evaluation work proportional to the number of values is charged before they
/// are converted and sorted.
fn read_holidays(arg: Option<&Expr>, ctx: &mut Evaluator) -> Result<Vec<i64>> {
    let arg = match arg {
        None | Some(Expr::Missing) => return Ok(Vec::new()),
        Some(arg) => arg,
    };
    #[cfg(test)]
    if crate::formula::eval::range_read_mode() == crate::formula::eval::RangeReadMode::Reference {
        let values = super::dense_reference::holiday_values(arg, ctx)?;
        return holiday_serials(values.iter(), ctx);
    }
    let values = range_arg(arg, ctx)?;
    ctx.charge_evaluation_work(values.len())?;
    holiday_serials(values.distinct_values(), ctx)
}

/// The days of `values`, as [`read_holidays`] gives them.
fn holiday_serials<'v>(
    values: impl Iterator<Item = &'v CellValue>,
    ctx: &Evaluator,
) -> Result<Vec<i64>> {
    let mut holidays = Vec::new();
    for value in values {
        let serial = match value {
            CellValue::Empty => continue,
            CellValue::Error(code) => return Err(failure(code)),
            value => number_not_logical(value, ctx)?,
        };
        holidays.push(Day::of(serial, ctx.date_system())?.serial);
    }
    holidays.sort_unstable();
    holidays.dedup();
    Ok(holidays)
}

/// The working days between the dates `start` and `end`, both included, negative
/// when the end comes first. `holidays` on the days of work of `holiday_weekend` are
/// subtracted.
pub(super) fn count_workdays(
    (start, end, holidays): (&Expr, &Expr, Option<&Expr>),
    weekend: Weekend,
    holiday_weekend: Weekend,
    ctx: &mut Evaluator,
) -> Result<CellValue> {
    let system = ctx.date_system();
    let from = Day::of(working_number(start, ctx)?, system)?.serial;
    let to = Day::of(working_number(end, ctx)?, system)?.serial;
    let holidays = read_holidays(holidays, ctx)?;
    let (start, end) = (from.min(to), from.max(to));
    let free = holidays
        .iter()
        .filter(|&&day| (start..=end).contains(&day) && holiday_weekend.is_workday(day))
        .count();
    let count = weekend.count(start, end) - free as i64;
    let count = if from > to { -count } else { count };
    Ok(CellValue::Number(count as f64))
}

/// The date that lies `days` working days, rounded down, after the date `start`.
///
/// See [`Weekend::read`] for `weekend`; an error value there is #NUM!, and a week
/// without working days is #VALUE!. Zero days give the start, whatever the
/// weekend and the holidays are. A result outside the calendar is #NUM!.
pub(super) fn add_workdays(
    (start, days): (&Expr, &Expr),
    weekend: Option<&Expr>,
    holidays: Option<&Expr>,
    ctx: &mut Evaluator,
) -> Result<CellValue> {
    let system = ctx.date_system();
    let start = Day::of(working_number(start, ctx)?, system)?.serial;
    // More days than the calendar has fail before the other arguments are read.
    let days = checked_trunc_i32(working_number(days, ctx)?.floor())
        .map(i64::from)
        .filter(|days| days.abs() <= LAST_SERIAL)
        .ok_or_else(num_error)?;
    let mut end = start;
    if days != 0 {
        let mut holidays = read_holidays(holidays, ctx)?;
        let weekend = Weekend::read(weekend, "#NUM!", ctx)?;
        let direction = days.signum();
        end = weekend
            .step(start, days.abs(), direction)
            .ok_or_else(|| failure("#VALUE!"))?;
        // Each holiday on the way moves the result one working day further. They
        // are different working days, so one pass in their order is exact.
        holidays.retain(|&day| (day - start) * direction > 0 && weekend.is_workday(day));
        if direction < 0 {
            holidays.reverse();
        }
        ctx.charge_evaluation_work(holidays.len() as u64)?;
        for holiday in holidays {
            if (end - holiday) * direction < 0 {
                break;
            }
            end = weekend.step(end, 1, direction).ok_or_else(num_error)?;
        }
    }
    let serial = system.stored_serial(end as f64);
    match serial_day(serial, system) {
        Some(_) => Ok(CellValue::Date(serial)),
        None => Err(num_error()),
    }
}

/// NETWORKDAYS.INTL(start_date, end_date, \[weekend\], \[holidays\]) - working
/// days between two dates, both included, negative when the end comes first.
///
/// See [`Weekend::read`] for the weekend, which is checked before the dates; an
/// error value there is #VALUE!. A holiday that is a value, and neither a
/// reference nor an array, counts unless it is a Saturday or Sunday, whatever the
/// weekend is.
fn networkdays_intl(args: &[Expr], ctx: &mut Evaluator, _: Mode) -> Result<Value> {
    check_arg_count("NETWORKDAYS.INTL", args, 2, 4)?;
    let weekend = Weekend::read(args.get(2), "#VALUE!", ctx)?;
    let holidays = args.get(3);
    let is_list = holidays
        .is_some_and(|arg| matches!(arg, Expr::Array(_)) || Reference::of_argument(arg).is_some());
    let holiday_weekend = if is_list { weekend } else { Weekend::DEFAULT };
    count_workdays(
        (&args[0], &args[1], holidays),
        weekend,
        holiday_weekend,
        ctx,
    )
    .map(Value::Scalar)
}

/// WORKDAY.INTL(start_date, days, \[weekend\], \[holidays\]) - the date that
/// lies a number of working days after or before a date; see [`add_workdays`].
fn fn_workday_intl(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("WORKDAY.INTL", args, 2, 4)?;
    add_workdays((&args[0], &args[1]), args.get(2), args.get(3), ctx)
}
