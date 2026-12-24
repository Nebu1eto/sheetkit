//! Securities, depreciation, and other financial functions: PRICE, VDB, and others.
//!
//! The rules that differ from the textbook formulas, such as those of COUPDAYS,
//! ODDFPRICE, and AMORDEGRC, reproduce results that were measured in Excel.

use crate::cell::CellValue;
use crate::date_serial::{DateSystem, SerialDay};
use crate::error::{Error, Result};
use crate::formula::ast::Expr;
use crate::formula::eval::{
    coerce_to_bool, finite_number, range_allocation_error, reference_number, Evaluator,
};
use crate::formula::functions::conversion::checked_trunc_i32;
use crate::formula::functions::date_time::{last_day_of_month, month_day_serial, serial_day};
use crate::formula::functions::table::{takes, Builtin, Parameter, Unions};
use crate::formula::functions::{check_arg_count, is_text, range_arg};

/// The function `name` of this family, given in uppercase and without a
/// prefix.
pub(super) fn lookup(name: &str) -> Option<Builtin> {
    use Parameter::{Array, Cells, NoReference, Value};
    const TOOLPAK: &[Parameter] = &[NoReference; 9];
    const REJECTED: Unions = Unions::Error("#VALUE!");
    Some(match name {
        "ACCRINT" => takes(fn_accrint, TOOLPAK),
        "ACCRINTM" => takes(fn_accrintm, TOOLPAK),
        "AMORDEGRC" => takes(fn_amordegrc, TOOLPAK),
        "AMORLINC" => takes(fn_amorlinc, TOOLPAK),
        "COUPDAYBS" => takes(fn_coupdaybs, TOOLPAK),
        "COUPDAYS" => takes(fn_coupdays, TOOLPAK),
        "COUPDAYSNC" => takes(fn_coupdaysnc, TOOLPAK),
        "COUPNCD" => takes(fn_coupncd, TOOLPAK),
        "COUPNUM" => takes(fn_coupnum, TOOLPAK),
        "COUPPCD" => takes(fn_couppcd, TOOLPAK),
        "DISC" => takes(fn_disc, TOOLPAK),
        "DURATION" => takes(fn_duration, TOOLPAK),
        "FVSCHEDULE" => takes(fn_fvschedule, &[NoReference, Cells]).unions(REJECTED),
        "INTRATE" => takes(fn_intrate, TOOLPAK),
        "ISPMT" => takes(fn_ispmt, &[Value; 4]),
        "MDURATION" => takes(fn_mduration, TOOLPAK),
        "MIRR" => takes(fn_mirr, &[Array, Value, Value]).unions(Unions::Values),
        "ODDFPRICE" => takes(fn_oddfprice, TOOLPAK),
        "ODDFYIELD" => takes(fn_oddfyield, TOOLPAK),
        "ODDLPRICE" => takes(fn_oddlprice, TOOLPAK),
        "ODDLYIELD" => takes(fn_oddlyield, TOOLPAK),
        "PDURATION" => takes(fn_pduration, &[Value; 3]),
        "PRICE" => takes(fn_price, TOOLPAK),
        "PRICEDISC" => takes(fn_pricedisc, TOOLPAK),
        "PRICEMAT" => takes(fn_pricemat, TOOLPAK),
        "RECEIVED" => takes(fn_received, TOOLPAK),
        "RRI" => takes(fn_rri, &[Value; 3]),
        "TBILLEQ" => takes(fn_tbilleq, TOOLPAK),
        "TBILLPRICE" => takes(fn_tbillprice, TOOLPAK),
        "TBILLYIELD" => takes(fn_tbillyield, TOOLPAK),
        "VDB" => takes(fn_vdb, &[Value; 7]),
        "YIELD" => takes(fn_yield, TOOLPAK),
        "YIELDDISC" => takes(fn_yielddisc, TOOLPAK),
        "YIELDMAT" => takes(fn_yieldmat, TOOLPAK),
        _ => return None,
    })
}

fn failure(code: &str) -> Error {
    Error::FormulaError(code.to_string())
}

fn num_error() -> Error {
    failure("#NUM!")
}

/// #NUM! unless `condition` holds.
fn require(condition: bool) -> Result<()> {
    condition.then_some(()).ok_or_else(num_error)
}

// Arguments

/// The arguments of an Analysis ToolPak function, which takes no logical values
/// and gives #N/A for an omitted argument without a default.
struct ToolPak<'a, 'c, 'e> {
    args: &'a [Expr],
    ctx: &'c mut Evaluator<'e>,
}

impl<'a, 'c, 'e> ToolPak<'a, 'c, 'e> {
    fn new(
        name: &str,
        args: &'a [Expr],
        ctx: &'c mut Evaluator<'e>,
        min: usize,
        max: usize,
    ) -> Result<Self> {
        check_arg_count(name, args, min, max)?;
        Ok(Self { args, ctx })
    }

    /// The number of the argument `index`, or `None` when it is omitted.
    fn given(&mut self, index: usize) -> Result<Option<f64>> {
        let arg = match self.args.get(index) {
            None | Some(Expr::Missing) => return Ok(None),
            Some(arg) => arg,
        };
        match self.ctx.eval_expr(arg)? {
            CellValue::Bool(_) => Err(failure("#VALUE!")),
            value => self.ctx.number(&value).map(Some),
        }
    }

    fn number(&mut self, index: usize) -> Result<f64> {
        self.given(index)?.ok_or_else(|| failure("#N/A"))
    }

    fn number_or(&mut self, index: usize, default: f64) -> Result<f64> {
        Ok(self.given(index)?.unwrap_or(default))
    }

    /// The day of a date; its time does not count.
    fn day(&mut self, index: usize) -> Result<Day> {
        let serial = self.number(index)?;
        Day::of(serial, self.ctx.date_system()).ok_or_else(num_error)
    }

    /// The coupons in a year: 1, 2, or 4.
    fn frequency(&mut self, index: usize) -> Result<Frequency> {
        match checked_trunc_i32(self.number(index)?) {
            Some(1) => Ok(Frequency { months: 12 }),
            Some(2) => Ok(Frequency { months: 6 }),
            Some(4) => Ok(Frequency { months: 3 }),
            _ => Err(num_error()),
        }
    }

    /// The day-count basis, 30/360 when omitted.
    fn basis(&mut self, index: usize) -> Result<Basis> {
        match checked_trunc_i32(self.number_or(index, 0.0)?.floor()) {
            Some(0) => Ok(Basis::Us30),
            Some(1) => Ok(Basis::Actual),
            Some(2) => Ok(Basis::Actual360),
            Some(3) => Ok(Basis::Actual365),
            Some(4) => Ok(Basis::European30),
            _ => Err(num_error()),
        }
    }

    /// Charges a loop of `steps` rounds.
    fn charge(&self, steps: u64) -> Result<()> {
        self.ctx.charge_evaluation_work(steps)
    }
}

/// The time between two coupons.
#[derive(Clone, Copy)]
struct Frequency {
    months: i64,
}

impl Frequency {
    fn per_year(self) -> f64 {
        12.0 / self.months as f64
    }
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
    /// The day of `serial` in `system`, or `None` outside its calendar.
    fn of(serial: f64, system: DateSystem) -> Option<Self> {
        let SerialDay {
            year, month, day, ..
        } = serial_day(serial, system)?;
        Some(Self {
            serial: system.api_serial(serial.floor()) as i64,
            year,
            month,
            day,
        })
    }

    fn date(self, system: DateSystem) -> CellValue {
        CellValue::Date(system.stored_serial(self.serial as f64))
    }

    /// The day `day` of a month, or its last one when it is shorter. `None`
    /// after 9999.
    fn in_month(year: i32, month: u32, day: u32) -> Option<Self> {
        if year > 9999 {
            return None;
        }
        let day = day.min(last_day_of_month(year, month));
        let serial = month_day_serial(year, month, day, DateSystem::V1900)? as i64;
        Some(Self {
            serial,
            year,
            month,
            day,
        })
    }

    fn month_index(self) -> i64 {
        i64::from(self.year) * 12 + i64::from(self.month) - 1
    }

    /// The day `months` later, or the last one of that month with `to_end`.
    /// #NUM! after 9999.
    fn shift(self, months: i64, to_end: bool) -> Result<Self> {
        self.try_shift(months, to_end).ok_or_else(num_error)
    }

    fn try_shift(self, months: i64, to_end: bool) -> Option<Self> {
        let total = self.month_index().checked_add(months)?;
        let year = i32::try_from(total.div_euclid(12)).ok()?;
        let month = u32::try_from(total.rem_euclid(12) + 1).ok()?;
        Self::in_month(year, month, if to_end { 31 } else { self.day })
    }

    fn earlier(self, other: Self) -> Self {
        if self.serial < other.serial {
            self
        } else {
            other
        }
    }

    fn later(self, other: Self) -> Self {
        if self.serial > other.serial {
            self
        } else {
            other
        }
    }

    fn is_month_end(self) -> bool {
        self.day >= last_day_of_month(self.year, self.month)
    }

    fn is_february_end(self) -> bool {
        self.month == 2 && self.is_month_end()
    }

    /// Whether the year is before the first one that has serials.
    fn is_before_calendar(self) -> bool {
        self.year < 1900
    }
}

fn is_leap_year(year: i32) -> bool {
    last_day_of_month(year, 2) == 29
}

/// Days from `start` to `end` with months of 30 days, as in the United States.
/// `whole_periods` turns an `end` at the end of a month into a day 30 whatever
/// `start` is.
fn us_30_days(start: Day, end: Day, whole_periods: bool) -> i64 {
    let mut end_day = i64::from(end.day);
    if end.is_february_end() && (start.is_february_end() || whole_periods)
        || end_day == 31 && (start.day >= 30 || whole_periods)
    {
        end_day = 30;
    }
    let start_day = if start.is_february_end() {
        30
    } else {
        i64::from(start.day.min(30))
    };
    (end.month_index() - start.month_index()) * 30 + end_day - start_day
}

/// How days and years are counted.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Basis {
    Us30,
    Actual,
    Actual360,
    Actual365,
    European30,
}

impl Basis {
    fn days(self, start: Day, end: Day) -> f64 {
        let days = match self {
            Self::Us30 => us_30_days(start, end, false),
            Self::European30 => {
                (end.month_index() - start.month_index()) * 30 + i64::from(end.day.min(30))
                    - i64::from(start.day.min(30))
            }
            _ => end.serial - start.serial,
        };
        days as f64
    }

    /// [`days`](Self::days), or 0 when `end` is before `start`.
    fn days_or_zero(self, start: Day, end: Day) -> f64 {
        self.days(start, end).max(0.0)
    }

    /// Days in the coupon period from `start` to `end`.
    fn period(self, start: Day, end: Day, frequency: Frequency) -> f64 {
        match self {
            Self::Actual => (end.serial - start.serial) as f64,
            Self::Actual365 => 365.0 / frequency.per_year(),
            _ => 360.0 / frequency.per_year(),
        }
    }

    /// Days in a year of the time from `start` to `end`.
    fn year(self, start: Day, end: Day) -> Result<f64> {
        match self {
            Self::Actual365 => return Ok(365.0),
            Self::Actual => {}
            _ => return Ok(360.0),
        }
        let (from, to) = ((start.month, start.day), (end.month, end.day));
        let has_leap_day = if start.year == end.year {
            is_leap_year(start.year)
        } else if end.year == start.year + 1 && from >= to {
            is_leap_year(start.year) && from <= (2, 29) || is_leap_year(end.year) && to >= (2, 29)
        } else {
            let first = Day::in_month(start.year, 1, 1).ok_or_else(num_error)?;
            let last = Day::in_month(end.year, 12, 31).ok_or_else(num_error)?;
            // The serials give 1900 a day that did not exist.
            let extra = i64::from(start.year == 1900);
            let days = (last.serial - first.serial + 1 - extra) as f64;
            return Ok(days / f64::from(end.year - start.year + 1));
        };
        Ok(if has_leap_day { 366.0 } else { 365.0 })
    }

    fn years(self, start: Day, end: Day) -> Result<f64> {
        Ok(self.days(start, end) / self.year(start, end)?)
    }
}

// Coupons

/// The coupon period that holds a settlement date, counted back from the
/// maturity date.
struct Coupons {
    settlement: Day,
    maturity: Day,
    frequency: Frequency,
    basis: Basis,
    /// The last coupon date up to the settlement; may be before the calendar.
    previous: Day,
    /// The first coupon date after the settlement.
    next: Day,
    /// Coupons after the settlement, the one at maturity included.
    count: u32,
}

impl Coupons {
    fn new(settlement: Day, maturity: Day, frequency: Frequency, basis: Basis) -> Result<Self> {
        require(settlement.serial < maturity.serial)?;
        let to_end = maturity.is_month_end();
        let step = frequency.months;
        let mut periods = (maturity.month_index() - settlement.month_index()) / step;
        let mut previous = maturity.shift(-step * periods, to_end)?;
        if previous.serial > settlement.serial {
            periods += 1;
            previous = maturity.shift(-step * periods, to_end)?;
        }
        Ok(Self {
            settlement,
            maturity,
            frequency,
            basis,
            previous,
            next: maturity.shift(-step * (periods - 1), to_end)?,
            count: u32::try_from(periods).map_err(|_| num_error())?,
        })
    }

    /// Reads the settlement, maturity, frequency, and basis of a COUP function.
    fn read(name: &str, args: &[Expr], ctx: &mut Evaluator) -> Result<Self> {
        let mut args = ToolPak::new(name, args, ctx, 3, 4)?;
        let (settlement, maturity) = (args.day(0)?, args.day(1)?);
        let (frequency, basis) = (args.frequency(2)?, args.basis(3)?);
        Self::new(settlement, maturity, frequency, basis)
    }

    /// The schedule, or #NUM! when it begins before the calendar.
    fn in_calendar(self) -> Result<Self> {
        require(!self.previous.is_before_calendar())?;
        Ok(self)
    }

    /// Days in the period.
    fn period(&self) -> f64 {
        self.basis.period(self.previous, self.next, self.frequency)
    }

    /// Days from the begin of the period to the settlement.
    fn accrued(&self) -> f64 {
        self.basis.days(self.previous, self.settlement)
    }

    /// Days from the settlement to the next coupon.
    fn remaining(&self) -> f64 {
        match self.basis {
            Basis::Us30 => us_30_days(self.previous, self.next, true) as f64 - self.accrued(),
            basis => basis.days(self.settlement, self.next),
        }
    }

    /// Days in the period as COUPDAYS counts them with basis 1. It walks from
    /// coupon to coupon, so that a day 31 stays a 28 once it has passed
    /// February, and only the last step returns to the end of a month.
    fn walked_period(&self) -> Result<f64> {
        let step = -self.frequency.months;
        let mut end = self.maturity;
        loop {
            let previous = end.shift(step, false)?;
            if previous.serial <= self.settlement.serial {
                break;
            }
            end = previous;
        }
        let mut start = end.shift(step, end.is_month_end())?;
        if start.serial > self.settlement.serial {
            end = start;
            start = end.shift(step, end.is_month_end())?;
        }
        // The serials count a day that did not exist, 1900-02-29.
        let extra = start.is_before_calendar() && end.serial > 60;
        Ok((end.serial - start.serial - i64::from(extra)) as f64)
    }
}

/// COUPDAYBS(settlement, maturity, frequency, \[basis\]) - days from the begin
/// of the coupon period to the settlement
fn fn_coupdaybs(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let coupons = Coupons::read("COUPDAYBS", args, ctx)?;
    let start = if coupons.previous.is_before_calendar() {
        Day::of(0.0, DateSystem::V1900).ok_or_else(num_error)?
    } else {
        coupons.previous
    };
    let days = coupons.basis.days(start, coupons.settlement);
    Ok(CellValue::Number(days))
}

/// COUPDAYS(settlement, maturity, frequency, \[basis\]) - days in the coupon
/// period with the settlement
fn fn_coupdays(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let coupons = Coupons::read("COUPDAYS", args, ctx)?;
    let days = if coupons.basis == Basis::Actual {
        ctx.charge_evaluation_work(u64::from(coupons.count))?;
        coupons.walked_period()?
    } else {
        coupons.period()
    };
    Ok(CellValue::Number(days))
}

/// COUPDAYSNC(settlement, maturity, frequency, \[basis\]) - days from the
/// settlement to the next coupon
fn fn_coupdaysnc(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let coupons = Coupons::read("COUPDAYSNC", args, ctx)?;
    Ok(CellValue::Number(coupons.remaining()))
}

/// COUPNCD(settlement, maturity, frequency, \[basis\]) - the next coupon date
fn fn_coupncd(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let coupons = Coupons::read("COUPNCD", args, ctx)?;
    Ok(coupons.next.date(ctx.date_system()))
}

/// COUPNUM(settlement, maturity, frequency, \[basis\]) - coupons from the
/// settlement to maturity
fn fn_coupnum(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let coupons = Coupons::read("COUPNUM", args, ctx)?.in_calendar()?;
    Ok(CellValue::Number(f64::from(coupons.count)))
}

/// COUPPCD(settlement, maturity, frequency, \[basis\]) - the last coupon date up
/// to the settlement, or 0 before 1900
fn fn_couppcd(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let coupons = Coupons::read("COUPPCD", args, ctx)?;
    if coupons.previous.is_before_calendar() {
        return Ok(CellValue::Date(0.0));
    }
    Ok(coupons.previous.date(ctx.date_system()))
}

// Prices and yields

/// Payments after a settlement, for a price that falls with the yield.
struct CashFlow {
    /// Coupons in a year.
    frequency: f64,
    /// The interest of a full period.
    coupon: f64,
    /// Periods from the settlement to the first payment.
    delay: f64,
    /// The first payment.
    first: f64,
    /// Payments of `coupon` after the first one.
    further: u32,
    redemption: f64,
    /// Interest that the price does not include.
    accrued: f64,
}

impl CashFlow {
    /// The payments of a security with even coupon periods.
    fn even(coupons: &Coupons, rate: f64, redemption: f64) -> Self {
        let frequency = coupons.frequency.per_year();
        let coupon = 100.0 * rate / frequency;
        let (period, accrued) = (coupons.period(), coupons.accrued());
        Self {
            frequency,
            coupon,
            delay: (period - accrued) / period,
            first: coupon,
            further: coupons.count.saturating_sub(1),
            redemption,
            accrued: coupon * accrued / period,
        }
    }

    /// Periods from the settlement to the redemption.
    fn periods(&self) -> f64 {
        f64::from(self.further) + self.delay
    }

    /// The price at a yield and its change with the yield.
    fn price(&self, yearly: f64, ctx: &Evaluator) -> Result<(f64, f64)> {
        ctx.charge_evaluation_work(u64::from(self.further) + 1)?;
        let growth = 1.0 + yearly / self.frequency;
        let mut value = 0.0;
        let mut weighted = 0.0;
        let mut add = |payment: f64, periods: f64| {
            let present = payment / growth.powf(periods);
            value += present;
            weighted += present * periods;
        };
        add(self.redemption, self.periods());
        add(self.first, self.delay);
        for payment in 1..=self.further {
            add(self.coupon, f64::from(payment) + self.delay);
        }
        let slope = -weighted / growth / self.frequency;
        Ok((value - self.accrued, slope))
    }

    /// The yield at which the price is `price`, or #NUM! when the search leaves
    /// the range of yields.
    ///
    /// Newton's method from an average yield. Excel does not document its start;
    /// with the weight 0.45 the search fails for the same extreme prices as in
    /// Excel.
    fn solve(&self, rate: f64, price: f64, ctx: &Evaluator) -> Result<f64> {
        let years = self.periods().ceil() / self.frequency;
        let mut yearly = (100.0 * rate + (self.redemption - price) / years)
            / (0.45 * self.redemption + 0.55 * price);
        for _ in 0..100 {
            require(yearly > -self.frequency)?;
            let (value, slope) = self.price(yearly, ctx)?;
            let next = yearly - (value - price) / slope;
            require(next.is_finite())?;
            if (next - yearly).abs() < 1e-10 {
                return Ok(next);
            }
            yearly = next;
        }
        Err(num_error())
    }
}

/// Reads the arguments of PRICE and YIELD: the coupons, the rate, the yield or
/// price, and the redemption.
fn read_even(args: &mut ToolPak) -> Result<(Coupons, [f64; 3])> {
    let basis = args.basis(6)?;
    let (settlement, maturity) = (args.day(0)?, args.day(1)?);
    let numbers = [args.number(2)?, args.number(3)?, args.number(4)?];
    let frequency = args.frequency(5)?;
    let coupons = Coupons::new(settlement, maturity, frequency, basis)?.in_calendar()?;
    Ok((coupons, numbers))
}

/// PRICE(settlement, maturity, rate, yld, redemption, frequency, \[basis\]) -
/// price per 100 of a security that pays periodic interest
fn fn_price(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let mut args = ToolPak::new("PRICE", args, ctx, 6, 7)?;
    let (coupons, [rate, yearly, redemption]) = read_even(&mut args)?;
    require(rate >= 0.0 && yearly >= 0.0 && redemption > 0.0)?;
    let flow = CashFlow::even(&coupons, rate, redemption);
    let price = if flow.further == 0 {
        // The last period bears simple interest.
        (redemption + flow.coupon) / (1.0 + flow.delay * yearly / flow.frequency) - flow.accrued
    } else {
        flow.price(yearly, args.ctx)?.0
    };
    Ok(finite_number(price))
}

/// YIELD(settlement, maturity, rate, pr, redemption, frequency, \[basis\]) -
/// yield of a security that pays periodic interest
fn fn_yield(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let mut args = ToolPak::new("YIELD", args, ctx, 6, 7)?;
    let (coupons, [rate, price, redemption]) = read_even(&mut args)?;
    require(rate >= 0.0 && price > 0.0 && redemption > 0.0)?;
    if rate == 0.0 && price == redemption {
        return Ok(CellValue::Number(0.0));
    }
    let flow = CashFlow::even(&coupons, rate, redemption);
    if flow.further > 0 {
        return Ok(finite_number(flow.solve(rate, price, args.ctx)?));
    }
    let remaining = coupons.basis.days(coupons.settlement, coupons.next);
    if remaining == 0.0 {
        return Ok(CellValue::Number(0.0));
    }
    let period = match coupons.basis {
        Basis::Actual360 | Basis::Actual365 => {
            Basis::Actual.period(coupons.previous, coupons.next, coupons.frequency)
        }
        _ => coupons.period(),
    };
    let interest = rate / flow.frequency;
    let paid = price / 100.0 + coupons.accrued() / period * interest;
    let gain = (redemption / 100.0 + interest) / paid - 1.0;
    Ok(finite_number(gain * flow.frequency * period / remaining))
}

/// The Macaulay duration in years, and the growth of a period at the yield.
fn duration(name: &str, args: &[Expr], ctx: &mut Evaluator) -> Result<(f64, f64)> {
    let mut args = ToolPak::new(name, args, ctx, 5, 6)?;
    let (settlement, maturity) = (args.day(0)?, args.day(1)?);
    let (rate, yearly) = (args.number(2)?, args.number(3)?);
    let (frequency, basis) = (args.frequency(4)?, args.basis(5)?);
    let coupons = Coupons::new(settlement, maturity, frequency, basis)?.in_calendar()?;
    require(rate >= 0.0 && yearly >= 0.0)?;
    let flow = CashFlow {
        accrued: 0.0,
        ..CashFlow::even(&coupons, rate, 100.0)
    };
    let growth = 1.0 + yearly / flow.frequency;
    let (value, slope) = flow.price(yearly, args.ctx)?;
    Ok((-slope / value * growth, growth))
}

/// DURATION(settlement, maturity, coupon, yld, frequency, \[basis\]) - Macaulay
/// duration in years
fn fn_duration(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let (years, _) = duration("DURATION", args, ctx)?;
    Ok(finite_number(years))
}

/// MDURATION(settlement, maturity, coupon, yld, frequency, \[basis\]) - modified
/// duration
fn fn_mduration(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let (years, growth) = duration("MDURATION", args, ctx)?;
    Ok(finite_number(years / growth))
}

// Odd first and last periods

/// The coupons between `start` and `end` as the functions for an odd first
/// period count them. They move `start` to the end of its month when `end` is
/// one, and the move counts as a coupon.
fn odd_coupon_count(start: Day, end: Day, frequency: Frequency, ctx: &Evaluator) -> Result<u32> {
    let ends_month = end.is_month_end();
    let to_end = if !ends_month && end.month != 2 && end.day > 28 {
        start.is_month_end()
    } else {
        ends_month
    };
    let from = start.shift(0, to_end)?;
    let mut count = u32::from(start.serial < from.serial);
    let mut months = frequency.months;
    while from
        .try_shift(months, to_end)
        .is_some_and(|day| day.serial < end.serial)
    {
        ctx.charge_evaluation_work(1)?;
        months += frequency.months;
        count += 1;
    }
    Ok(count)
}

/// Reads the arguments of ODDFPRICE and ODDFYIELD: the payments, the rate, and
/// the yield or price.
fn read_odd_first(args: &mut ToolPak) -> Result<(CashFlow, f64, f64)> {
    let (settlement, maturity) = (args.day(0)?, args.day(1)?);
    let (issue, first) = (args.day(2)?, args.day(3)?);
    let (rate, given, redemption) = (args.number(4)?, args.number(5)?, args.number(6)?);
    let (frequency, basis) = (args.frequency(7)?, args.basis(8)?);
    require(
        maturity.serial > first.serial
            && first.serial > settlement.serial
            && settlement.serial > issue.serial,
    )?;
    let schedule = Coupons::new(first, maturity, frequency, basis)?;
    require(schedule.previous.serial == first.serial)?;

    let coupons = Coupons::new(settlement, first, frequency, basis)?.in_calendar()?;
    let period = coupons.period();
    let coupon = 100.0 * rate / frequency.per_year();
    let first_days = basis.days_or_zero(issue, first);
    // Excel has no result for a first period as long as an even one.
    require(first_days != period)?;
    let flow = |length: f64, accrued: f64, delay: f64, further: u32| CashFlow {
        frequency: frequency.per_year(),
        coupon,
        delay,
        first: coupon * length,
        further,
        redemption,
        accrued: coupon * accrued,
    };
    if first_days < period {
        let accrued = basis.days_or_zero(issue, settlement) / period;
        let delay = basis.days_or_zero(settlement, first) / period;
        let payments = flow(first_days / period, accrued, delay, schedule.count);
        return Ok((payments, rate, given));
    }

    let periods = Coupons::new(issue, first, frequency, basis)?.count;
    args.charge(u64::from(periods))?;
    let (mut length, mut accrued) = (0.0, 0.0);
    let mut end = first;
    for index in (1..=periods).rev() {
        let start = end.shift(-frequency.months, false)?;
        let normal = if basis == Basis::Actual {
            basis.days(start, end)
        } else {
            period
        };
        length += if index > 1 {
            1.0
        } else {
            basis.days_or_zero(issue, end) / normal
        };
        accrued += basis.days_or_zero(issue.later(start), settlement.earlier(end)) / normal;
        end = start;
    }
    let remaining = match basis {
        Basis::Actual360 | Basis::Actual365 => coupons.remaining().max(0.0),
        _ => period - coupons.accrued(),
    };
    let whole = odd_coupon_count(settlement, first, frequency, args.ctx)?;
    let further = odd_coupon_count(first, maturity, frequency, args.ctx)? + 1;
    let delay = f64::from(whole) + remaining / period;
    Ok((flow(length, accrued, delay, further), rate, given))
}

/// ODDFPRICE(settlement, maturity, issue, first_coupon, rate, yld, redemption,
/// frequency, \[basis\]) - price per 100 with an odd first period
fn fn_oddfprice(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let mut args = ToolPak::new("ODDFPRICE", args, ctx, 8, 9)?;
    let (flow, rate, yearly) = read_odd_first(&mut args)?;
    require(rate >= 0.0 && yearly >= 0.0 && flow.redemption > 0.0)?;
    Ok(finite_number(flow.price(yearly, args.ctx)?.0))
}

/// ODDFYIELD(settlement, maturity, issue, first_coupon, rate, pr, redemption,
/// frequency, \[basis\]) - yield with an odd first period
fn fn_oddfyield(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let mut args = ToolPak::new("ODDFYIELD", args, ctx, 8, 9)?;
    let (flow, rate, price) = read_odd_first(&mut args)?;
    require(rate >= 0.0 && price > 0.0 && flow.redemption > 0.0)?;
    Ok(finite_number(flow.solve(rate, price, args.ctx)?))
}

/// An odd last period, in even coupon periods.
struct OddLast {
    /// The whole period.
    length: f64,
    /// Its part before the settlement.
    accrued: f64,
    /// Its part after the settlement.
    remaining: f64,
    /// The interest of an even period.
    coupon: f64,
    /// Coupons in a year.
    frequency: f64,
    /// The yield or price.
    given: f64,
    redemption: f64,
}

impl OddLast {
    fn read(name: &str, args: &[Expr], ctx: &mut Evaluator) -> Result<Self> {
        let mut args = ToolPak::new(name, args, ctx, 7, 8)?;
        let (settlement, maturity, last) = (args.day(0)?, args.day(1)?, args.day(2)?);
        let (rate, given, redemption) = (args.number(3)?, args.number(4)?, args.number(5)?);
        let (frequency, basis) = (args.frequency(6)?, args.basis(7)?);
        require(maturity.serial > settlement.serial && settlement.serial > last.serial)?;
        require(rate >= 0.0 && redemption > 0.0)?;
        let whole_days = |start: Day, end: Day| match basis {
            Basis::Us30 => us_30_days(start, end, true).max(0) as f64,
            _ => basis.days_or_zero(start, end),
        };
        let periods = Coupons::new(last, maturity, frequency, basis)?
            .in_calendar()?
            .count;
        args.charge(u64::from(periods))?;
        let (mut length, mut accrued, mut remaining) = (0.0, 0.0, 0.0);
        let mut start = last;
        for index in 1..=periods {
            let end = start.shift(frequency.months, false)?;
            let normal = whole_days(start, end);
            let days = if index < periods {
                normal
            } else {
                whole_days(start, maturity)
            };
            length += days / normal;
            if end.serial < settlement.serial {
                accrued += days / normal;
            } else if start.serial < settlement.serial {
                accrued += basis.days_or_zero(start, settlement) / normal;
            }
            remaining +=
                basis.days_or_zero(settlement.later(start), maturity.earlier(end)) / normal;
            start = end;
        }
        Ok(Self {
            length,
            accrued,
            remaining,
            coupon: 100.0 * rate / frequency.per_year(),
            frequency: frequency.per_year(),
            given,
            redemption,
        })
    }
}

/// ODDLPRICE(settlement, maturity, last_interest, rate, yld, redemption,
/// frequency, \[basis\]) - price per 100 with an odd last period
fn fn_oddlprice(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let odd = OddLast::read("ODDLPRICE", args, ctx)?;
    require(odd.given >= 0.0)?;
    let paid = odd.length * odd.coupon + odd.redemption;
    let growth = odd.remaining * odd.given / odd.frequency + 1.0;
    Ok(finite_number(paid / growth - odd.accrued * odd.coupon))
}

/// ODDLYIELD(settlement, maturity, last_interest, rate, pr, redemption,
/// frequency, \[basis\]) - yield with an odd last period
fn fn_oddlyield(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let odd = OddLast::read("ODDLYIELD", args, ctx)?;
    require(odd.given > 0.0)?;
    let cost = odd.accrued * odd.coupon + odd.given;
    let gain = odd.length * odd.coupon + odd.redemption - cost;
    Ok(finite_number(gain / cost * odd.frequency / odd.remaining))
}

// Discounted securities and interest at maturity

/// Reads the arguments of a function for a security without coupons: two
/// positive numbers, and the years from settlement to maturity.
fn read_discounted(name: &str, args: &[Expr], ctx: &mut Evaluator) -> Result<(f64, f64, f64)> {
    let mut args = ToolPak::new(name, args, ctx, 4, 5)?;
    let basis = args.basis(4)?;
    let (settlement, maturity) = (args.day(0)?, args.day(1)?);
    let (first, second) = (args.number(2)?, args.number(3)?);
    require(settlement.serial < maturity.serial && first > 0.0 && second > 0.0)?;
    Ok((first, second, basis.years(settlement, maturity)?))
}

/// DISC(settlement, maturity, pr, redemption, \[basis\]) - discount rate
fn fn_disc(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let (price, redemption, years) = read_discounted("DISC", args, ctx)?;
    Ok(finite_number((redemption - price) / redemption / years))
}

/// INTRATE(settlement, maturity, investment, redemption, \[basis\]) - interest
/// rate of a fully invested security
fn fn_intrate(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let (investment, redemption, years) = read_discounted("INTRATE", args, ctx)?;
    let gain = (redemption - investment) / investment;
    Ok(finite_number(gain / years))
}

/// PRICEDISC(settlement, maturity, discount, redemption, \[basis\]) - price of a
/// discounted security
fn fn_pricedisc(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let (discount, redemption, years) = read_discounted("PRICEDISC", args, ctx)?;
    Ok(finite_number(redemption - discount * redemption * years))
}

/// RECEIVED(settlement, maturity, investment, discount, \[basis\]) - amount at
/// maturity of a fully invested security
fn fn_received(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let (investment, discount, years) = read_discounted("RECEIVED", args, ctx)?;
    let share = 1.0 - discount * years;
    require(share > 0.0)?;
    Ok(finite_number(investment / share))
}

/// YIELDDISC(settlement, maturity, pr, redemption, \[basis\]) - yield of a
/// discounted security
fn fn_yielddisc(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let (price, redemption, years) = read_discounted("YIELDDISC", args, ctx)?;
    Ok(finite_number((redemption - price) / price / years))
}

/// A security that pays its interest at maturity. The times are in years.
struct AtMaturity {
    issue_to_maturity: f64,
    issue_to_settlement: f64,
    settlement_to_maturity: f64,
    rate: f64,
    /// The yield or price.
    given: f64,
}

impl AtMaturity {
    fn read(name: &str, args: &[Expr], ctx: &mut Evaluator) -> Result<Self> {
        let mut args = ToolPak::new(name, args, ctx, 5, 6)?;
        let basis = args.basis(5)?;
        let (settlement, maturity, issue) = (args.day(0)?, args.day(1)?, args.day(2)?);
        let (rate, given) = (args.number(3)?, args.number(4)?);
        require(issue.serial < settlement.serial && settlement.serial < maturity.serial)?;
        require(rate >= 0.0)?;
        let year = basis.year(issue, settlement)?;
        let (whole, before) = (basis.days(issue, maturity), basis.days(issue, settlement));
        Ok(Self {
            issue_to_maturity: whole / year,
            issue_to_settlement: before / year,
            settlement_to_maturity: (whole - before) / year,
            rate,
            given,
        })
    }
}

/// PRICEMAT(settlement, maturity, issue, rate, yld, \[basis\]) - price per 100 of
/// a security that pays interest at maturity
fn fn_pricemat(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let security = AtMaturity::read("PRICEMAT", args, ctx)?;
    require(security.given >= 0.0)?;
    let paid = 100.0 + security.issue_to_maturity * security.rate * 100.0;
    let growth = 1.0 + security.settlement_to_maturity * security.given;
    let accrued = security.issue_to_settlement * security.rate * 100.0;
    Ok(finite_number(paid / growth - accrued))
}

/// YIELDMAT(settlement, maturity, issue, rate, pr, \[basis\]) - yield of a
/// security that pays interest at maturity
fn fn_yieldmat(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let security = AtMaturity::read("YIELDMAT", args, ctx)?;
    require(security.given > 0.0)?;
    let cost = security.given / 100.0 + security.issue_to_settlement * security.rate;
    let gain = 1.0 + security.issue_to_maturity * security.rate - cost;
    Ok(finite_number(gain / cost / security.settlement_to_maturity))
}

/// ACCRINTM(issue, settlement, rate, \[par\], \[basis\]) - interest of a security
/// that pays it at maturity
fn fn_accrintm(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let mut args = ToolPak::new("ACCRINTM", args, ctx, 4, 5)?;
    let (issue, settlement) = (args.day(0)?, args.day(1)?);
    let (rate, par) = (args.number(2)?, args.number_or(3, 1000.0)?);
    let basis = args.basis(4)?;
    require(issue.serial <= settlement.serial && rate > 0.0 && par > 0.0)?;
    let years = basis.years(issue, settlement)?;
    Ok(finite_number(par * rate * years))
}

/// ACCRINT(issue, first_interest, settlement, rate, \[par\], frequency, \[basis\],
/// \[calc_method\]) - accrued interest of a security that pays periodic interest
///
/// With a false `calc_method` whole periods before the one with the settlement
/// do not count.
fn fn_accrint(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let mut args = ToolPak::new("ACCRINT", args, ctx, 6, 8)?;
    let (issue, first, settlement) = (args.day(0)?, args.day(1)?, args.day(2)?);
    let (rate, par) = (args.number(3)?, args.number_or(4, 1000.0)?);
    let (frequency, basis) = (args.frequency(5)?, args.basis(6)?);
    let from_issue = match args.args.get(7) {
        None | Some(Expr::Missing) => true,
        Some(method) => {
            let method = args.ctx.eval_expr(method)?;
            if is_text(&method) {
                return Err(failure("#VALUE!"));
            }
            args.ctx.number(&method)? != 0.0
        }
    };
    require(rate > 0.0 && par > 0.0 && issue.serial < settlement.serial)?;

    let (step, to_end) = (frequency.months, first.is_month_end());
    let regular = first.shift(-step, to_end)?;
    let mut start = regular;
    if settlement.serial > first.serial && from_issue {
        start = first;
        loop {
            args.charge(1)?;
            let next = start.shift(step, to_end)?;
            if next.serial >= settlement.serial {
                break;
            }
            start = next;
        }
    }
    // Serial 0 is no date here. Only the real days of a period depend on where it
    // starts.
    require(first.serial >= 1)?;
    require(!start.is_before_calendar())?;
    require(basis != Basis::Actual || !regular.is_before_calendar())?;
    let mut periods =
        basis.days(issue.later(start), settlement) / basis.period(regular, first, frequency);
    while start.serial > issue.serial {
        args.charge(1)?;
        let end = start;
        start = end.shift(-step, to_end)?;
        require(!start.is_before_calendar())?;
        if issue.serial <= start.serial {
            if from_issue {
                periods += 1.0;
            }
            continue;
        }
        let whole = match basis {
            Basis::Us30 | Basis::Actual360 => us_30_days(start, end, true) as f64,
            Basis::European30 => basis.days(start, end),
            _ => basis.period(start, end, frequency),
        };
        periods += basis.days(issue, end) / whole;
    }
    Ok(finite_number(par * rate / frequency.per_year() * periods))
}

// Treasury bills

/// Reads the arguments of a Treasury bill function: the days to maturity, at
/// most one year, and a positive number.
fn read_bill(name: &str, args: &[Expr], ctx: &mut Evaluator) -> Result<(f64, f64)> {
    let mut args = ToolPak::new(name, args, ctx, 3, 3)?;
    let (settlement, maturity) = (args.day(0)?, args.day(1)?);
    let given = args.number(2)?;
    require(settlement.serial < maturity.serial && given > 0.0)?;
    // A year from February 29 ends on March 1.
    if let Some(later) = settlement.try_shift(12, false) {
        let overflow = i64::from(settlement.day) - i64::from(later.day);
        require(maturity.serial <= later.serial + overflow)?;
    }
    Ok(((maturity.serial - settlement.serial) as f64, given))
}

/// TBILLEQ(settlement, maturity, discount) - bond-equivalent yield
fn fn_tbilleq(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let (days, discount) = read_bill("TBILLEQ", args, ctx)?;
    require(discount * days < 360.0)?;
    if days <= 182.0 {
        return Ok(finite_number(365.0 * discount / (360.0 - discount * days)));
    }
    // Two half-years, of which the first one bears simple interest.
    let price = (100.0 - discount * 100.0 * days / 360.0) / 100.0;
    let years = days / if days == 366.0 { 366.0 } else { 365.0 };
    let root = (years * years - (2.0 * years - 1.0) * (1.0 - 1.0 / price)).sqrt();
    Ok(finite_number(2.0 * (root - years) / (2.0 * years - 1.0)))
}

/// TBILLPRICE(settlement, maturity, discount) - price per 100
fn fn_tbillprice(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let (days, discount) = read_bill("TBILLPRICE", args, ctx)?;
    let price = 100.0 * (1.0 - discount * days / 360.0);
    require(price >= 0.0)?;
    Ok(finite_number(price))
}

/// TBILLYIELD(settlement, maturity, pr) - yield
fn fn_tbillyield(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let (days, price) = read_bill("TBILLYIELD", args, ctx)?;
    Ok(finite_number((100.0 - price) / price * 360.0 / days))
}

// Depreciation

/// Charges a loop over the periods up to `last`, which is not below 0.
///
/// # Errors
///
/// Beyond 100 million periods the stored result stays: Excel takes a minute for
/// them, and it never ends above 2^53, where adding 1 changes nothing.
pub(super) fn charge_periods(last: f64, ctx: &Evaluator) -> Result<()> {
    const MAX_PERIODS: f64 = 1e8;
    if last > MAX_PERIODS {
        return Err(ctx.cannot_calculate("a loop over more than 100 million periods"));
    }
    ctx.charge_evaluation_work(last.ceil() as u64)
}

/// An asset in the French accounting system.
struct FrenchAsset {
    cost: f64,
    salvage: f64,
    period: f64,
    rate: f64,
    /// The first period in years; 0 stands for a whole one.
    first_years: f64,
}

impl FrenchAsset {
    fn read(name: &str, args: &[Expr], ctx: &mut Evaluator) -> Result<Self> {
        let mut args = ToolPak::new(name, args, ctx, 6, 7)?;
        let cost = args.number(0)?;
        let (purchased, first_end) = (args.day(1)?, args.day(2)?);
        let (salvage, period, rate) = (args.number(3)?, args.number(4)?, args.number(5)?);
        require(cost > 0.0 && salvage >= 0.0 && salvage <= cost)?;
        require(period >= 0.0 && rate > 0.0 && purchased.serial <= first_end.serial)?;
        let basis = args.basis(6)?;
        require(basis != Basis::Actual360)?;
        let year = match basis {
            Basis::Actual if is_leap_year(purchased.year) => 366.0,
            Basis::Actual | Basis::Actual365 => 365.0,
            _ => 360.0,
        };
        let without_leap_day = |day: Day| match basis {
            Basis::Actual | Basis::Actual365 if day.month == 2 && day.day == 29 => Day {
                serial: day.serial - 1,
                day: 28,
                ..day
            },
            _ => day,
        };
        let days = basis.days(without_leap_day(purchased), without_leap_day(first_end));
        Ok(Self {
            cost,
            salvage,
            period,
            rate,
            first_years: days / year,
        })
    }

    /// The depreciation of the first period at a yearly `rate`.
    fn first(&self, rate: f64) -> f64 {
        let yearly = self.cost * rate;
        let first = if self.first_years == 0.0 {
            yearly
        } else {
            yearly * self.first_years
        };
        first.min(self.cost - self.salvage)
    }
}

/// AMORLINC(cost, date_purchased, first_period, salvage, period, rate, \[basis\])
/// - linear depreciation of an accounting period
fn fn_amorlinc(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let asset = FrenchAsset::read("AMORLINC", args, ctx)?;
    let first = asset.first(asset.rate);
    if asset.period == 0.0 {
        return Ok(finite_number(first));
    }
    let total = asset.cost - asset.salvage;
    let yearly = asset.cost * asset.rate;
    // A fraction of the period 1 is that period.
    let whole_years = asset.period.trunc().max(1.0) - 1.0;
    let rest = total - first - whole_years * yearly;
    // What rounding leaves of the value is no depreciation.
    if rest <= total * 1e-14 {
        return Ok(CellValue::Number(0.0));
    }
    Ok(finite_number(rest.min(yearly)))
}

/// AMORDEGRC(cost, date_purchased, first_period, salvage, period, rate, \[basis\])
/// - declining depreciation of an accounting period in whole units
fn fn_amordegrc(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let asset = FrenchAsset::read("AMORDEGRC", args, ctx)?;
    let round = |value: f64| (value + 0.5).floor();
    let years = (1.0 / asset.rate).ceil();
    require(years >= 3.0)?;
    if asset.cost == asset.salvage {
        return Ok(CellValue::Number(0.0));
    }
    let coefficient = if years < 5.0 {
        1.5
    } else if years < 7.0 {
        2.0
    } else {
        2.5
    };
    let mut rate = asset.rate * coefficient;
    let first = round(asset.first(rate));
    if asset.period == 0.0 {
        return Ok(finite_number(first));
    }
    let period = asset.period.trunc();
    let last = if asset.first_years == 0.0 {
        years - 2.0
    } else {
        years - 1.0
    };
    if period < 1.0 || period > last {
        return Ok(CellValue::Number(0.0));
    }
    charge_periods(period, ctx)?;
    let mut book = asset.cost - first;
    let mut index = 1.0;
    loop {
        // The last period but one takes the half, and the last one the rest.
        let share = if index == last - 1.0 {
            rate = 1.0;
            0.5
        } else {
            rate
        };
        let depreciation = if book < asset.salvage {
            0.0
        } else {
            book * share
        };
        if index >= period {
            return Ok(finite_number(round(depreciation)));
        }
        book -= depreciation;
        index += 1.0;
    }
}

/// VDB(cost, salvage, life, start_period, end_period, \[factor\], \[no_switch\]) -
/// declining-balance depreciation between two times
fn fn_vdb(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("VDB", args, 5, 7)?;
    let mut numbers = [0.0, 0.0, 0.0, 0.0, 0.0, 2.0];
    for (number, arg) in numbers.iter_mut().zip(args) {
        *number = ctx.eval_number(arg)?;
    }
    let [cost, salvage, life, start, end, factor] = numbers;
    let no_switch = match args.get(6) {
        Some(arg) => coerce_to_bool(&ctx.eval_expr(arg)?)?,
        None => false,
    };
    require(cost >= 0.0 && salvage >= 0.0 && factor >= 0.0)?;
    require(start >= 0.0 && end >= start && life >= end)?;
    if life == 0.0 {
        return Err(failure("#DIV/0!"));
    }
    charge_periods(end, ctx)?;
    let share = (factor / life).min(1.0);
    let total = if no_switch {
        declining_balance(cost, salvage, share, start, end)
    } else {
        switching_balance(cost, salvage, factor, life, start, end)
    };
    Ok(finite_number(total))
}

/// Depreciation from `start` to `end` that takes `share` of the book value in
/// every whole period.
fn declining_balance(cost: f64, salvage: f64, share: f64, start: f64, end: f64) -> f64 {
    let mut total = 0.0;
    let mut from = start.floor();
    while from < end {
        let to = from + 1.0;
        let before = cost * (1.0 - share).powf(from);
        let after = cost * (1.0 - share).powf(to);
        total += (before - after.max(salvage)).max(0.0) * (to.min(end) - from.max(start));
        from = to;
    }
    total
}

/// Depreciation from `start` to `end` that declines by `factor`, or the
/// linear depreciation over the remaining life once this is more. The periods
/// begin at the fraction of `start`.
fn switching_balance(cost: f64, salvage: f64, factor: f64, life: f64, start: f64, end: f64) -> f64 {
    let yearly = |book: f64, time: f64| {
        let declining = (book * factor / life).min(book);
        let linear = (book - salvage) / (life - time);
        if linear > declining {
            linear
        } else {
            declining.min(book - salvage)
        }
    };
    let mut book = cost;
    let mut time = start.fract();
    if time > 0.0 {
        book -= (yearly(book, 0.0) * time).max(0.0);
    }
    let mut total = 0.0;
    while time < end {
        let depreciation = yearly(book, time);
        if time >= start {
            total += depreciation * (end - time).min(1.0);
        }
        book -= depreciation;
        time += 1.0;
    }
    total
}

// Growth and rates

/// FVSCHEDULE(principal, schedule) - value after a series of interest rates
///
/// Text among the rates is #VALUE!, but a single value may spell its rate.
fn fn_fvschedule(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let mut args = ToolPak::new("FVSCHEDULE", args, ctx, 2, 2)?;
    let mut value = args.number(0)?;
    let schedule = match args.args.get(1) {
        None | Some(Expr::Missing) => return Err(failure("#N/A")),
        Some(schedule) => schedule,
    };
    let rates = range_arg(schedule, args.ctx)?;
    let is_value = rates.len() == 1 && !matches!(schedule, Expr::Array(_));
    for (_, rate) in rates.non_empty() {
        let rate = match rate {
            CellValue::Error(code) => return Err(failure(code)),
            CellValue::Bool(_) => return Err(failure("#VALUE!")),
            rate if is_value => args.ctx.number(rate)?,
            rate => reference_number(rate).ok_or_else(|| failure("#VALUE!"))?,
        };
        value *= 1.0 + rate;
    }
    Ok(finite_number(value))
}

/// ISPMT(rate, per, nper, pv) - interest of a period with equal repayments
fn fn_ispmt(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ISPMT", args, 4, 4)?;
    let rate = ctx.eval_number(&args[0])?;
    let period = ctx.eval_number(&args[1])?;
    let periods = ctx.eval_number(&args[2])?;
    let present = ctx.eval_number(&args[3])?;
    if periods == 0.0 {
        return Err(failure("#DIV/0!"));
    }
    Ok(finite_number(present * rate * (period / periods - 1.0)))
}

/// MIRR(values, finance_rate, reinvest_rate) - internal rate of return with
/// separate rates for payments and income
fn fn_mirr(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("MIRR", args, 3, 3)?;
    let view = range_arg(&args[0], ctx)?;
    ctx.charge_written_out(view.repeated_count())?;
    let mut flows = Vec::new();
    for (_, value) in view.non_empty() {
        if let CellValue::Error(code) = value {
            return Err(failure(code));
        }
        if let Some(number) = reference_number(value) {
            flows.try_reserve(1).map_err(|_| range_allocation_error())?;
            flows.push(number);
        }
    }
    let finance = 1.0 + ctx.eval_number(&args[1])?;
    let reinvest = 1.0 + ctx.eval_number(&args[2])?;
    let (mut paid, mut earned) = (0.0, 0.0);
    for (index, flow) in flows.iter().enumerate() {
        let (sum, growth) = if *flow < 0.0 {
            (&mut paid, finance)
        } else if *flow > 0.0 {
            (&mut earned, reinvest)
        } else {
            continue;
        };
        if growth == 0.0 && index > 0 {
            return Err(failure("#DIV/0!"));
        }
        *sum += *flow / f64::powf(growth, index as f64);
    }
    if paid == 0.0 || flows.len() < 2 {
        return Err(failure("#DIV/0!"));
    }
    let periods = (flows.len() - 1) as f64;
    let ratio = -earned * reinvest.powf(periods) / paid;
    Ok(finite_number(ratio.powf(1.0 / periods) - 1.0))
}

/// PDURATION(rate, pv, fv) - periods until an investment reaches a value
fn fn_pduration(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("PDURATION", args, 3, 3)?;
    let rate = ctx.eval_number(&args[0])?;
    let present = ctx.eval_number(&args[1])?;
    let future = ctx.eval_number(&args[2])?;
    require(rate > 0.0 && present > 0.0 && future > 0.0)?;
    let periods = (future.ln() - present.ln()) / (1.0 + rate).ln();
    Ok(finite_number(periods))
}

/// RRI(nper, pv, fv) - interest rate for the growth of an investment
fn fn_rri(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("RRI", args, 3, 3)?;
    let periods = ctx.eval_number(&args[0])?;
    let present = ctx.eval_number(&args[1])?;
    let future = ctx.eval_number(&args[2])?;
    require(periods > 0.0)?;
    if present == 0.0 && future == 0.0 {
        return Ok(CellValue::Number(0.0));
    }
    let growth = future / present;
    require(growth >= 0.0)?;
    Ok(finite_number(growth.powf(1.0 / periods) - 1.0))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::formula::eval::CellSnapshot;
    use crate::formula::parser::parse_formula;

    fn eval(formula: &str, system: DateSystem) -> Result<CellValue> {
        let snapshot = CellSnapshot::new("Sheet1".to_string());
        Evaluator::new(&snapshot)
            .with_date_system(system)
            .eval_expr(&parse_formula(formula).unwrap())
    }

    #[test]
    fn dates_are_serials_of_the_1904_system() {
        // 2019-02-15 and 2024-08-31 in both systems.
        for (name, more, shift) in [
            ("COUPNCD", "2,1", DateSystem::OFFSET_DAYS),
            ("COUPPCD", "2,1", DateSystem::OFFSET_DAYS),
            ("COUPDAYS", "2,1", 0.0),
            ("PRICE", "0.05,0.06,100,2,1", 0.0),
            ("DISC", "97.5,100,1", 0.0),
        ] {
            let number =
                |system, dates: &str| match eval(&format!("{name}({dates},{more})"), system)
                    .unwrap()
                {
                    CellValue::Number(number) | CellValue::Date(number) => number,
                    other => panic!("{name}: {other:?}"),
                };
            let in_1900 = number(DateSystem::V1900, "43511,45535");
            let in_1904 = number(DateSystem::V1904, "42049,44073");
            assert_eq!(in_1904, in_1900 - shift, "{name}");
        }
    }

    #[test]
    fn huge_arguments_end_early() {
        let eval = |formula: &str| eval(formula, DateSystem::V1900);
        let num_value = CellValue::Error("#NUM!".to_string());
        for formula in [
            "VDB(100,0,1E300,0,1E299)",
            "VDB(100,0,1E300,0,1E299,2,TRUE)",
            "AMORDEGRC(100,1,1,0,1E299,1E-300)",
        ] {
            let error = eval(formula).unwrap_err();
            assert!(!matches!(error, Error::FormulaError(_)), "{formula}");
        }
        for formula in [
            "AMORLINC(100,1,1,0,1E300,0.1)",
            "AMORDEGRC(100,1,1,0,1E300,0.1)",
        ] {
            assert_eq!(eval(formula).unwrap(), CellValue::Number(0.0), "{formula}");
        }
        for formula in [
            "COUPNUM(1E300,2E300,2)",
            "COUPNUM(1,2,1E300)",
            "PRICE(1,2,0.1,0.1,100,2,1E300)",
            "ACCRINT(2958000,2958465,2958465,0.1,1000,4,1E300)",
        ] {
            assert_eq!(eval(formula).unwrap(), num_value, "{formula}");
        }
    }
}
