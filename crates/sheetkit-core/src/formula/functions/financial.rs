//! Financial formula functions: FV, PV, NPV, IRR, PMT, IPMT, PPMT, RATE, NPER,
//! DB, DDB, SLN, SYD, EFFECT, NOMINAL, DOLLARDE, DOLLARFR, CUMPRINC, CUMIPMT,
//! XNPV, XIRR.

use crate::cell::CellValue;
use crate::date_serial::DateSystem;
use crate::error::Result;
use crate::formula::ast::Expr;
use crate::formula::eval::{cell_error_code, range_allocation_error, Evaluator};
use crate::formula::functions::conversion::{checked_trunc_i32, snapped_floor};
use crate::formula::functions::date_ext::tool_pak_number;
use crate::formula::functions::date_time::serial_day;
use crate::formula::functions::financial_ext::charge_periods;
use crate::formula::functions::{check_arg_count, finite_number_or_num_error};

/// The payment type at `index`: 1, payments at the beginning of a period, for
/// every number except 0, also for a fraction.
fn payment_type(args: &[Expr], index: usize, ctx: &mut Evaluator) -> Result<i32> {
    match args.get(index) {
        Some(arg) => Ok(i32::from(ctx.eval_number(arg)? != 0.0)),
        None => Ok(0),
    }
}

/// FV(rate, nper, pmt, \[pv\], \[type\])
pub fn fn_fv(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("FV", args, 3, 5)?;
    let rate = ctx.eval_number(&args[0])?;
    let nper = ctx.eval_number(&args[1])?;
    let pmt = ctx.eval_number(&args[2])?;
    let pv = if args.len() > 3 {
        ctx.eval_number(&args[3])?
    } else {
        0.0
    };
    let pmt_type = payment_type(args, 4, ctx)?;
    let fv = calc_fv(rate, nper, pmt, pv, pmt_type);
    Ok(CellValue::Number(fv))
}

/// PV(rate, nper, pmt, \[fv\], \[type\])
pub fn fn_pv(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("PV", args, 3, 5)?;
    let rate = ctx.eval_number(&args[0])?;
    let nper = ctx.eval_number(&args[1])?;
    let pmt = ctx.eval_number(&args[2])?;
    let fv = if args.len() > 3 {
        ctx.eval_number(&args[3])?
    } else {
        0.0
    };
    let pmt_type = payment_type(args, 4, ctx)?;
    if rate == -1.0 && nper > 0.0 {
        return Ok(CellValue::Error("#DIV/0!".to_string()));
    }
    let pv = calc_pv(rate, nper, pmt, fv, pmt_type);
    Ok(CellValue::Number(pv))
}

/// NPV(rate, value1, \[value2\], ...)
pub fn fn_npv(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("NPV", args, 2, 255)?;
    let rate = ctx.eval_number(&args[0])?;
    let values = ctx.collect_numbers(&args[1..])?;
    let mut npv = 0.0;
    for (i, v) in values.iter().enumerate() {
        npv += v / (1.0 + rate).powi(i as i32 + 1);
    }
    Ok(CellValue::Number(npv))
}

/// IRR(values, \[guess\])
pub fn fn_irr(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("IRR", args, 1, 2)?;
    let guess = if args.len() > 1 {
        ctx.eval_number(&args[1])?
    } else {
        0.1
    };
    let resolved = ctx.resolve_index(&args[0])?;
    let argument = resolved.as_deref().unwrap_or(&args[0]);
    let has_elements = matches!(
        argument,
        Expr::Array(_) | Expr::CellRef(_) | Expr::Range { .. } | Expr::ReferenceOp { .. }
    );
    let values = match ctx.collect_numbers(std::slice::from_ref(argument)) {
        // Unlike an error value, an error in a cell or an array is always #VALUE!.
        Err(error) if has_elements && cell_error_code(&error).is_some() => {
            return Ok(CellValue::Error("#VALUE!".to_string()));
        }
        values => values?,
    };
    let irr = match calc_irr(&values, guess, ctx)? {
        None if guess > -1.0 => bisect_irr(&values, guess, ctx)?,
        irr => irr,
    };
    Ok(match irr {
        Some(irr) => CellValue::Number(irr),
        None => CellValue::Error("#NUM!".to_string()),
    })
}

/// PMT(rate, nper, pv, \[fv\], \[type\])
pub fn fn_pmt(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("PMT", args, 3, 5)?;
    let rate = ctx.eval_number(&args[0])?;
    let nper = ctx.eval_number(&args[1])?;
    let pv = ctx.eval_number(&args[2])?;
    let fv = if args.len() > 3 {
        ctx.eval_number(&args[3])?
    } else {
        0.0
    };
    let pmt_type = payment_type(args, 4, ctx)?;
    let pmt = calc_pmt(rate, nper, pv, fv, pmt_type);
    Ok(CellValue::Number(pmt))
}

/// IPMT(rate, per, nper, pv, \[fv\], \[type\])
pub fn fn_ipmt(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("IPMT", args, 4, 6)?;
    let rate = ctx.eval_number(&args[0])?;
    let per = ctx.eval_number(&args[1])?;
    let nper = ctx.eval_number(&args[2])?;
    let pv = ctx.eval_number(&args[3])?;
    let fv = if args.len() > 4 {
        ctx.eval_number(&args[4])?
    } else {
        0.0
    };
    let pmt_type = payment_type(args, 5, ctx)?;
    if per < 1.0 || per >= nper + 1.0 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let ipmt = calc_ipmt(rate, per, nper, pv, fv, pmt_type);
    Ok(CellValue::Number(ipmt))
}

/// PPMT(rate, per, nper, pv, \[fv\], \[type\])
pub fn fn_ppmt(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("PPMT", args, 4, 6)?;
    let rate = ctx.eval_number(&args[0])?;
    let per = ctx.eval_number(&args[1])?;
    let nper = ctx.eval_number(&args[2])?;
    let pv = ctx.eval_number(&args[3])?;
    let fv = if args.len() > 4 {
        ctx.eval_number(&args[4])?
    } else {
        0.0
    };
    let pmt_type = payment_type(args, 5, ctx)?;
    if per < 1.0 || per >= nper + 1.0 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    Ok(CellValue::Number(calc_ppmt(
        rate, per, nper, pv, fv, pmt_type,
    )))
}

/// RATE(nper, pmt, pv, \[fv\], \[type\], \[guess\])
pub fn fn_rate(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("RATE", args, 3, 6)?;
    let nper = ctx.eval_number(&args[0])?;
    let pmt = ctx.eval_number(&args[1])?;
    let pv = ctx.eval_number(&args[2])?;
    let fv = if args.len() > 3 {
        ctx.eval_number(&args[3])?
    } else {
        0.0
    };
    let pmt_type = payment_type(args, 4, ctx)?;
    let guess = if args.len() > 5 {
        ctx.eval_number(&args[5])?
    } else {
        0.1
    };
    match calc_rate(nper, pmt, pv, fv, pmt_type, guess, ctx)? {
        Some(rate) => Ok(CellValue::Number(rate)),
        None => Ok(CellValue::Error("#NUM!".to_string())),
    }
}

/// NPER(rate, pmt, pv, \[fv\], \[type\])
pub fn fn_nper(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("NPER", args, 3, 5)?;
    let rate = ctx.eval_number(&args[0])?;
    let pmt = ctx.eval_number(&args[1])?;
    let pv = ctx.eval_number(&args[2])?;
    let fv = if args.len() > 3 {
        ctx.eval_number(&args[3])?
    } else {
        0.0
    };
    let pmt_type = payment_type(args, 4, ctx)?;
    if rate == 0.0 {
        if pmt == 0.0 {
            return Ok(CellValue::Error("#DIV/0!".to_string()));
        }
        return Ok(CellValue::Number(-(pv + fv) / pmt));
    }
    let z = pmt * (1.0 + rate * pmt_type as f64) / rate;
    let numer = -fv + z;
    let denom = pv + z;
    if numer <= 0.0 && denom <= 0.0 {
        return Ok(CellValue::Number((numer / denom).ln() / (1.0 + rate).ln()));
    }
    if numer / denom <= 0.0 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    Ok(CellValue::Number((numer / denom).ln() / (1.0 + rate).ln()))
}

/// DB(cost, salvage, life, period, \[month\])
///
/// The rate comes from the whole `life`, which may have a fraction. A period
/// below 1 is the first one, and the period after the last whole year exists
/// only when the first year has less than 12 months.
pub fn fn_db(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("DB", args, 4, 5)?;
    let num_error = || Ok(CellValue::Error("#NUM!".to_string()));
    let cost = ctx.eval_number(&args[0])?;
    let salvage = ctx.eval_number(&args[1])?;
    let life = ctx.eval_number(&args[2])?;
    let period_value = ctx.eval_number(&args[3])?;
    let month_value = if args.len() > 4 {
        ctx.eval_number(&args[4])?
    } else {
        12.0
    };
    let (Some(whole_years), Some(period), Some(month)) = (
        checked_trunc_i32(life),
        checked_trunc_i32(period_value),
        checked_trunc_i32(snapped_floor(month_value)),
    ) else {
        return num_error();
    };
    let last_period = if month == 12 {
        Some(whole_years)
    } else {
        whole_years.checked_add(1)
    };
    if life <= 0.0
        || period_value <= 0.0
        || last_period.is_none_or(|last| period > last)
        || !cost.is_finite()
        || !salvage.is_finite()
        || cost < 0.0
        || salvage < 0.0
        || !(1..=12).contains(&month)
    {
        return num_error();
    }
    if cost == 0.0 {
        return Ok(CellValue::Number(0.0));
    }
    let rate = (1.0 - (salvage / cost).powf(1.0 / life)) * 1000.0;
    let rate = rate.round() / 1000.0;
    if !rate.is_finite() {
        return num_error();
    }
    ctx.charge_evaluation_work(u64::try_from(period.saturating_sub(2).max(0)).unwrap_or(u64::MAX))?;
    let first_year_dep = cost * rate * month as f64 / 12.0;
    if !first_year_dep.is_finite() {
        return num_error();
    }
    let is_after_whole_years = period > whole_years;
    if period_value < 1.0 || period == 1 && !is_after_whole_years {
        return Ok(CellValue::Number(first_year_dep));
    }
    let mut total_depreciation = first_year_dep;
    for _ in 2..period {
        let dep = (cost - total_depreciation) * rate;
        total_depreciation += dep;
        if !dep.is_finite() || !total_depreciation.is_finite() {
            return num_error();
        }
    }
    let dep = (cost - total_depreciation) * rate;
    if is_after_whole_years {
        return finite_number_or_num_error(dep * (12 - month) as f64 / 12.0);
    }
    finite_number_or_num_error(dep)
}

/// DDB(cost, salvage, life, period, \[factor\])
///
/// The period may have a fraction, and one below 1 is the first one.
pub fn fn_ddb(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("DDB", args, 4, 5)?;
    let cost = ctx.eval_number(&args[0])?;
    let salvage = ctx.eval_number(&args[1])?;
    let life = ctx.eval_number(&args[2])?;
    let period = ctx.eval_number(&args[3])?;
    let factor = if args.len() > 4 {
        ctx.eval_number(&args[4])?
    } else {
        2.0
    };
    if !cost.is_finite()
        || !salvage.is_finite()
        || !life.is_finite()
        || !factor.is_finite()
        || life <= 0.0
        || period <= 0.0
        || period > life
        || cost < 0.0
        || salvage < 0.0
        || factor <= 0.0
    {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let rate = (factor / life).min(1.0);
    let value = cost * (1.0 - rate).powf(period.max(1.0) - 1.0);
    finite_number_or_num_error((value * rate).min(value - salvage).max(0.0))
}

/// SLN(cost, salvage, life)
pub fn fn_sln(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("SLN", args, 3, 3)?;
    let cost = ctx.eval_number(&args[0])?;
    let salvage = ctx.eval_number(&args[1])?;
    let life = ctx.eval_number(&args[2])?;
    if life == 0.0 {
        return Ok(CellValue::Error("#DIV/0!".to_string()));
    }
    Ok(CellValue::Number((cost - salvage) / life))
}

/// SYD(cost, salvage, life, per)
pub fn fn_syd(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("SYD", args, 4, 4)?;
    let cost = ctx.eval_number(&args[0])?;
    let salvage = ctx.eval_number(&args[1])?;
    let life = ctx.eval_number(&args[2])?;
    let per = ctx.eval_number(&args[3])?;
    if life <= 0.0 || per <= 0.0 || per > life {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let sum_of_years = life * (life + 1.0) / 2.0;
    let dep = (cost - salvage) * (life - per + 1.0) / sum_of_years;
    Ok(CellValue::Number(dep))
}

/// EFFECT(nominal_rate, npery)
pub fn fn_effect(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("EFFECT", args, 2, 2)?;
    let nominal = tool_pak_number(&args[0], ctx)?;
    let Some(npery) = checked_trunc_i32(tool_pak_number(&args[1], ctx)?) else {
        return Ok(CellValue::Error("#NUM!".to_string()));
    };
    if nominal <= 0.0 || npery < 1 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let result = (1.0 + nominal / npery as f64).powi(npery) - 1.0;
    Ok(CellValue::Number(result))
}

/// NOMINAL(effect_rate, npery)
pub fn fn_nominal(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("NOMINAL", args, 2, 2)?;
    let effect = tool_pak_number(&args[0], ctx)?;
    let Some(npery) = checked_trunc_i32(tool_pak_number(&args[1], ctx)?) else {
        return Ok(CellValue::Error("#NUM!".to_string()));
    };
    if effect <= 0.0 || npery < 1 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let result = npery as f64 * ((1.0 + effect).powf(1.0 / npery as f64) - 1.0);
    Ok(CellValue::Number(result))
}

/// The denominator of DOLLARDE and DOLLARFR, or the error value for a negative
/// number and for one below 1.
fn denominator(arg: &Expr, ctx: &mut Evaluator) -> Result<std::result::Result<i32, CellValue>> {
    let error = |code: &str| Err(CellValue::Error(code.to_string()));
    let value = tool_pak_number(arg, ctx)?;
    Ok(match checked_trunc_i32(value) {
        Some(_) if value < 0.0 => error("#NUM!"),
        Some(0) => error("#DIV/0!"),
        Some(fraction) => Ok(fraction),
        None => error("#NUM!"),
    })
}

/// DOLLARDE(fractional_dollar, fraction)
pub fn fn_dollarde(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("DOLLARDE", args, 2, 2)?;
    let fractional = tool_pak_number(&args[0], ctx)?;
    let fraction = match denominator(&args[1], ctx)? {
        Ok(fraction) => fraction,
        Err(error) => return Ok(error),
    };
    let sign = if fractional < 0.0 { -1.0 } else { 1.0 };
    let abs_val = fractional.abs();
    let int_part = abs_val.floor();
    let frac_part = abs_val - int_part;
    let digits = (fraction as f64).log10().ceil() as u32;
    let power = 10f64.powi(digits as i32);
    let frac_decimal = frac_part * power / fraction as f64;
    Ok(CellValue::Number(sign * (int_part + frac_decimal)))
}

/// DOLLARFR(decimal_dollar, fraction)
pub fn fn_dollarfr(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("DOLLARFR", args, 2, 2)?;
    let decimal = tool_pak_number(&args[0], ctx)?;
    let fraction = match denominator(&args[1], ctx)? {
        Ok(fraction) => fraction,
        Err(error) => return Ok(error),
    };
    let sign = if decimal < 0.0 { -1.0 } else { 1.0 };
    let abs_val = decimal.abs();
    let int_part = abs_val.floor();
    let frac_part = abs_val - int_part;
    let digits = (fraction as f64).log10().ceil() as u32;
    let power = 10f64.powi(digits as i32);
    let frac_result = frac_part * fraction as f64 / power;
    Ok(CellValue::Number(sign * (int_part + frac_result)))
}

/// A loan and the periods that CUMIPMT and CUMPRINC add up.
struct LoanPeriods {
    rate: f64,
    nper: f64,
    pv: f64,
    /// The first and the last whole period. There is none when the first one is
    /// larger.
    first: i32,
    last: i32,
    pmt_type: i32,
}

impl LoanPeriods {
    /// Reads the six arguments and charges the loop over the periods; `None`
    /// stands for #NUM!. The start and the end are compared with their fractions,
    /// and the type must be exactly 0 or 1.
    fn read(args: &[Expr], ctx: &mut Evaluator) -> Result<Option<Self>> {
        let mut numbers = [0.0; 6];
        for (number, arg) in numbers.iter_mut().zip(args) {
            *number = tool_pak_number(arg, ctx)?;
        }
        let [rate, nper, pv, start, end, pmt_type] = numbers;
        let is_valid = numbers.iter().all(|number| number.is_finite())
            && rate > 0.0
            && nper > 0.0
            && pv > 0.0
            && start >= 1.0
            && start <= end
            && end <= nper
            && (pmt_type == 0.0 || pmt_type == 1.0);
        let (true, Some(first), Some(last)) = (
            is_valid,
            checked_trunc_i32(start.ceil()),
            checked_trunc_i32(end),
        ) else {
            return Ok(None);
        };
        charge_periods((f64::from(last) - f64::from(first) + 1.0).max(0.0), ctx)?;
        Ok(Some(Self {
            rate,
            nper,
            pv,
            first,
            last,
            pmt_type: i32::from(pmt_type != 0.0),
        }))
    }

    fn interest(&self, period: i32) -> f64 {
        let period = f64::from(period);
        calc_ipmt(self.rate, period, self.nper, self.pv, 0.0, self.pmt_type)
    }

    fn principal(&self, period: i32) -> f64 {
        let period = f64::from(period);
        calc_ppmt(self.rate, period, self.nper, self.pv, 0.0, self.pmt_type)
    }
}

/// CUMIPMT(rate, nper, pv, start_period, end_period, type)
pub fn fn_cumipmt(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("CUMIPMT", args, 6, 6)?;
    let Some(loan) = LoanPeriods::read(args, ctx)? else {
        return Ok(CellValue::Error("#NUM!".to_string()));
    };
    let mut total = 0.0;
    for period in loan.first..=loan.last {
        total += loan.interest(period);
        if !total.is_finite() {
            return Ok(CellValue::Error("#NUM!".to_string()));
        }
    }
    Ok(CellValue::Number(total))
}

/// CUMPRINC(rate, nper, pv, start_period, end_period, type)
pub fn fn_cumprinc(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("CUMPRINC", args, 6, 6)?;
    let Some(loan) = LoanPeriods::read(args, ctx)? else {
        return Ok(CellValue::Error("#NUM!".to_string()));
    };
    let mut total = 0.0;
    for period in loan.first..=loan.last {
        total += loan.principal(period);
        if !total.is_finite() {
            return Ok(CellValue::Error("#NUM!".to_string()));
        }
    }
    Ok(CellValue::Number(total))
}

/// Replaces the `dates` of cash flows by the days from the first one; times do
/// not count. `None` when a date is outside the calendar of `system` or before
/// the first one.
fn count_from_first(dates: &mut [f64], system: DateSystem) -> Option<()> {
    let first = dates.first()?.floor();
    for date in dates {
        serial_day(*date, system)?;
        *date = date.floor() - first;
        if *date < 0.0 {
            return None;
        }
    }
    Some(())
}

/// XNPV(rate, values, dates)
pub fn fn_xnpv(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("XNPV", args, 3, 3)?;
    let rate = tool_pak_number(&args[0], ctx)?;
    let values = ctx.collect_numbers(&args[1..2])?;
    let mut dates = ctx.collect_numbers(&args[2..3])?;
    if values.len() != dates.len() || values.is_empty() {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    // The first date is after serial 0, unlike in XIRR.
    let system = ctx.date_system();
    let is_after_zero = system.api_serial(dates[0].floor()) >= 1.0;
    if rate <= 0.0 || !is_after_zero || count_from_first(&mut dates, system).is_none() {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let mut npv = 0.0;
    for (value, days) in values.iter().zip(dates.iter()) {
        let growth = (1.0 + rate).powf(days / 365.0);
        if !growth.is_finite() {
            return Ok(CellValue::Error("#NUM!".to_string()));
        }
        npv += value / growth;
    }
    Ok(CellValue::Number(npv))
}

/// XIRR(values, dates, \[guess\])
pub fn fn_xirr(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("XIRR", args, 2, 3)?;
    // An error among the dates comes before one among the values.
    let mut dates = ctx.collect_numbers(&args[1..2])?;
    let values = ctx.collect_numbers(&args[0..1])?;
    let guess = if args.len() > 2 {
        ctx.eval_number(&args[2])?
    } else {
        0.1
    };
    if values.len() != dates.len() || values.len() < 2 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let has_positive = values.iter().any(|v| *v > 0.0);
    let has_negative = values.iter().any(|v| *v < 0.0);
    if !has_positive || !has_negative {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    if count_from_first(&mut dates, ctx.date_system()).is_none() {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    if guess <= -1.0 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let irr = match calc_xirr(&values, &dates, guess, ctx)? {
        Some(irr) => Some(irr),
        None => bisect_xirr(&values, &dates, guess, ctx)?,
    };
    // Excel finds no gain from a guess below 0 and no loss from one of 1 or more.
    let is_in_reach = |irr: &f64| !(guess < 0.0 && *irr > 0.0 || guess >= 1.0 && *irr < 0.0);
    Ok(match irr.filter(is_in_reach) {
        Some(irr) => CellValue::Number(irr),
        None => CellValue::Error("#NUM!".to_string()),
    })
}

fn calc_fv(rate: f64, nper: f64, pmt: f64, pv: f64, pmt_type: i32) -> f64 {
    if rate == 0.0 {
        return -(pv + pmt * nper);
    }
    let pow = (1.0 + rate).powf(nper);
    let factor = if pmt_type != 0 { 1.0 + rate } else { 1.0 };
    -(pv * pow + pmt * factor * (pow - 1.0) / rate)
}

fn calc_pv(rate: f64, nper: f64, pmt: f64, fv: f64, pmt_type: i32) -> f64 {
    if rate == 0.0 {
        return -(fv + pmt * nper);
    }
    let pow = (1.0 + rate).powf(nper);
    let factor = if pmt_type != 0 { 1.0 + rate } else { 1.0 };
    -(fv + pmt * factor * (pow - 1.0) / rate) / pow
}

fn calc_pmt(rate: f64, nper: f64, pv: f64, fv: f64, pmt_type: i32) -> f64 {
    if rate == 0.0 {
        return -(pv + fv) / nper;
    }
    let factor = if pmt_type != 0 { 1.0 + rate } else { 1.0 };
    if rate <= -1.0 {
        if rate == -1.0 {
            return f64::NAN;
        }
        let pow = (1.0 + rate).powf(nper);
        return -(pv * pow + fv) / (factor * (pow - 1.0) / rate);
    }
    // Without a loss of digits for a small rate. For a loan so long that the growth is no
    // number the payment is the interest.
    -(pv + (pv + fv) / (nper * rate.ln_1p()).exp_m1()) * rate / factor
}

/// The part of the payment for `per` that pays back the loan. It grows with the rate from
/// period to period; the difference of the payment and the interest would lose all digits
/// at the start of a long loan.
fn calc_ppmt(rate: f64, per: f64, nper: f64, pv: f64, fv: f64, pmt_type: i32) -> f64 {
    let is_all_principal = rate == 0.0 || pmt_type != 0 && per == 1.0;
    if is_all_principal || rate <= -1.0 {
        let interest = calc_ipmt(rate, per, nper, pv, fv, pmt_type);
        return calc_pmt(rate, nper, pv, fv, pmt_type) - interest;
    }
    let factor = if pmt_type != 0 { 1.0 + rate } else { 1.0 };
    let first = (pv + fv) * rate / factor;
    let log = rate.ln_1p();
    let growth = nper * log;
    if growth < 0.0 {
        -first * ((per - 1.0) * log).exp() / growth.exp_m1()
    } else {
        first * ((per - 1.0 - nper) * log).exp() / (-growth).exp_m1()
    }
}

fn calc_ipmt(rate: f64, per: f64, nper: f64, pv: f64, fv: f64, pmt_type: i32) -> f64 {
    if rate == 0.0 || pmt_type != 0 && per == 1.0 {
        return 0.0;
    }
    let factor = if pmt_type != 0 { 1.0 + rate } else { 1.0 };
    if rate <= -1.0 {
        let pmt = calc_pmt(rate, nper, pv, fv, pmt_type);
        return calc_fv(rate, per - 1.0, pmt, pv, pmt_type) * rate / factor;
    }
    let log = rate.ln_1p();
    let growth = nper * log;
    let passed = (per - 1.0) * log;
    let left = (per - 1.0 - nper) * log;
    if growth < 0.0 {
        let interest = fv * passed.exp_m1() - pv * passed.exp() * (-left).exp_m1();
        interest * rate / factor / growth.exp_m1()
    } else {
        // Both terms are divided by e^growth.
        let interest = fv * left.exp() * (-passed).exp_m1() - pv * left.exp_m1();
        interest * rate / factor / (-growth).exp_m1()
    }
}

/// Evaluation work of one Newton iteration over `values`.
fn newton_iteration_work(values: &[f64]) -> u64 {
    u64::try_from(values.len()).unwrap_or(u64::MAX)
}

/// Solve IRR by Newton iteration, charging each iteration's pass over
/// `values` before it runs. Returns `None` when there is no solution.
fn calc_irr(values: &[f64], guess: f64, ctx: &Evaluator) -> Result<Option<f64>> {
    let has_positive = values.iter().any(|v| *v > 0.0);
    let has_negative = values.iter().any(|v| *v < 0.0);
    if !has_positive || !has_negative {
        return Ok(None);
    }
    let iteration_work = newton_iteration_work(values);
    let mut rate = guess;
    for _ in 0..100 {
        ctx.charge_evaluation_work(iteration_work)?;
        let mut npv = 0.0;
        let mut dnpv = 0.0;
        for (i, v) in values.iter().enumerate() {
            let denom = (1.0 + rate).powi(i as i32);
            if denom == 0.0 {
                return Ok(None);
            }
            npv += v / denom;
            dnpv -= (i as f64) * v / (1.0 + rate).powi(i as i32 + 1);
        }
        if dnpv.abs() < 1e-15 {
            return Ok(None);
        }
        let new_rate = rate - npv / dnpv;
        if (new_rate - rate).abs() < 1e-10 {
            return Ok((new_rate > -1.0).then_some(new_rate));
        }
        rate = new_rate;
    }
    Ok(None)
}

/// Solve RATE by Newton iteration, charging one unit of evaluation work per
/// iteration. Returns `None` when there is no solution.
fn calc_rate(
    nper: f64,
    pmt: f64,
    pv: f64,
    fv: f64,
    pmt_type: i32,
    guess: f64,
    ctx: &Evaluator,
) -> Result<Option<f64>> {
    let mut rate = guess;
    for _ in 0..100 {
        ctx.charge_evaluation_work(1)?;
        if rate <= -1.0 {
            return Ok(None);
        }
        let pow = (1.0 + rate).powf(nper);
        let factor = if pmt_type != 0 { 1.0 + rate } else { 1.0 };
        let (y, dy) = if rate == 0.0 {
            // The limits of the terms below.
            let payments = nper * (nper - 1.0) / 2.0 + if pmt_type != 0 { nper } else { 0.0 };
            (pv + pmt * nper + fv, pv * nper + pmt * payments)
        } else {
            let y = pv * pow + pmt * factor * (pow - 1.0) / rate + fv;
            let dy = pv * nper * (1.0 + rate).powf(nper - 1.0)
                + pmt
                    * (factor * nper * (1.0 + rate).powf(nper - 1.0) / rate
                        - factor * (pow - 1.0) / (rate * rate)
                        + if pmt_type != 0 {
                            (pow - 1.0) / rate
                        } else {
                            0.0
                        });
            (y, dy)
        };
        if dy.abs() < 1e-15 {
            return Ok(None);
        }
        let new_rate = rate - y / dy;
        if (new_rate - rate).abs() < 1e-10 {
            return Ok((new_rate > -1.0).then_some(new_rate));
        }
        rate = new_rate;
    }
    Ok(None)
}

/// Finds the rate of [`calc_irr`] where Newton's method leaves the possible rates, as for
/// most losses. `None` for a loss that Excel does not find either: over more than two
/// periods one that leaves less than a thousandth of the money, as measured.
fn bisect_irr(values: &[f64], guess: f64, ctx: &Evaluator) -> Result<Option<f64>> {
    const SMALLEST_REST: f64 = 1e-3;
    let mut days = Vec::new();
    days.try_reserve_exact(values.len())
        .map_err(|_| range_allocation_error())?;
    days.extend((0..values.len()).map(|period| period as f64 * 365.0));
    let periods = values.len().saturating_sub(1) as f64;
    let is_found = |rate: &f64| {
        // The rest is rounded: a rate of -90 % leaves exactly a thousandth in three periods.
        periods <= 2.0 || (1.0 + rate).powf(periods) > SMALLEST_REST * 0.99
    };
    Ok(bisect_xirr(values, &days, guess, ctx)?.filter(is_found))
}

/// Finds the rate of [`calc_xirr`] by halving an interval of logarithms of the growth
/// in a year, where Newton's method leaves the possible rates. `None` when the earliest
/// and the latest flow have the same sign, and for a rate of -1 or above 1E11, which is
/// #NUM! in Excel.
fn bisect_xirr(values: &[f64], days: &[f64], guess: f64, ctx: &Evaluator) -> Result<Option<f64>> {
    const MAX_RATE: f64 = 1e11;
    /// Growths beyond e to the power of this number are outside the possible rates.
    const MAX_LOG: f64 = 40.0;
    /// Halvings of the interval, after which it is as narrow as a number allows.
    const HALVINGS: u32 = 64;
    let last = days.iter().copied().fold(0.0, f64::max);
    // Excel gives up where the growth from the guess is no number, as over 8000 years.
    if !(1.0 + guess).powf(last / 365.0).is_finite() {
        return Ok(None);
    }
    // The sum of the flows, discounted to the first day or, for a loss, to the last one,
    // so that no factor is above 1.
    let sum_at = |log: f64| -> f64 {
        let from = if log < 0.0 { last } else { 0.0 };
        let flows = values.iter().zip(days);
        flows
            .map(|(value, day)| value * (-log * (day - from) / 365.0).exp())
            .sum()
    };
    let work = newton_iteration_work(values).saturating_mul(u64::from(HALVINGS) + 2);
    ctx.charge_evaluation_work(work)?;
    let (mut low, mut high) = (-MAX_LOG, MAX_LOG);
    let is_positive = sum_at(low) > 0.0;
    if is_positive == (sum_at(high) > 0.0) {
        // Without a rate that fits there is none for Excel either. It finds one of several
        // rates or none, by a rule that is not known.
        ctx.charge_evaluation_work(newton_iteration_work(values).saturating_mul(100))?;
        let mut logs = (-50..50).map(|step| f64::from(step) / 10.0);
        return if logs.any(|log| (sum_at(log) > 0.0) != is_positive) {
            Err(ctx.cannot_calculate("the rate of flows that have several"))
        } else {
            Ok(None)
        };
    }
    for _ in 0..HALVINGS {
        let middle = low + (high - low) / 2.0;
        if (sum_at(middle) > 0.0) == is_positive {
            low = middle;
        } else {
            high = middle;
        }
    }
    let rate = high.exp_m1();
    Ok((rate > -1.0 && rate <= MAX_RATE).then_some(rate))
}

/// Solve XIRR by Newton iteration, charging each iteration's pass over
/// `values` before it runs. Returns `None` when there is no solution.
/// `days` are counted from the first cash flow.
fn calc_xirr(values: &[f64], days: &[f64], guess: f64, ctx: &Evaluator) -> Result<Option<f64>> {
    let iteration_work = newton_iteration_work(values);
    let mut rate = guess;
    for _ in 0..100 {
        ctx.charge_evaluation_work(iteration_work)?;
        if rate <= -1.0 {
            return Ok(None);
        }
        let mut npv = 0.0;
        let mut dnpv = 0.0;
        for (v, days) in values.iter().zip(days) {
            let days = days / 365.0;
            let denom = (1.0 + rate).powf(days);
            if denom == 0.0 || !denom.is_finite() {
                return Ok(None);
            }
            npv += v / denom;
            dnpv -= days * v / ((1.0 + rate).powf(days + 1.0));
        }
        if dnpv.abs() < 1e-15 {
            return Ok(None);
        }
        let new_rate = rate - npv / dnpv;
        if (new_rate - rate).abs() < 1e-10 {
            return Ok(Some(new_rate));
        }
        rate = new_rate;
    }
    Ok(None)
}

#[cfg(test)]
mod tests {
    use crate::cell::CellValue;
    use crate::error::Error;
    use crate::formula::eval::{evaluate, CellSnapshot};
    use crate::formula::parser::parse_formula;

    fn eval_with_data(formula: &str, data: &[(&str, u32, u32, CellValue)]) -> CellValue {
        let mut snap = CellSnapshot::new("Sheet1".to_string());
        for (sheet, col, row, val) in data {
            snap.set_cell(sheet, *col, *row, val.clone());
        }
        let expr = parse_formula(formula).unwrap();
        evaluate(&expr, &snap).unwrap()
    }

    fn eval(formula: &str) -> CellValue {
        eval_with_data(formula, &[])
    }

    fn assert_approx(result: CellValue, expected: f64, tol: f64) {
        match result {
            CellValue::Number(n) => {
                assert!((n - expected).abs() < tol, "expected ~{expected}, got {n}");
            }
            other => panic!("expected number ~{expected}, got {other:?}"),
        }
    }

    #[test]
    fn fv_basic() {
        assert_approx(eval("FV(0.06/12,10,-200,-500,1)"), 2581.4033740601, 0.01);
    }

    /// Losses from 1 % to 99.99 % over 1 to 30 equal flows, in years and in months.
    #[test]
    fn xirr_finds_every_plain_loss() {
        for (count, days) in (1..=30).flat_map(|count| [(count, 365.0), (count, 30.0)]) {
            for step in 0..=100 {
                let rate = -1.0 + 0.99_f64 * (0.0001_f64 / 0.99).powf(f64::from(step) / 100.0);
                let growth = |day: f64| (1.0 + rate).powf(day / 365.0);
                let dates = (0..=count).map(|index| f64::from(index) * days);
                let cost: f64 = dates.clone().skip(1).map(|day| 100.0 / growth(day)).sum();
                let mut data = Vec::new();
                for (row, day) in (1..).zip(dates) {
                    let value = if row == 1 { -cost } else { 100.0 };
                    data.push(("Sheet1", 1, row, CellValue::Number(value)));
                    data.push(("Sheet1", 2, row, CellValue::Number(40000.0 + day)));
                }
                let last = count + 1;
                let result = eval_with_data(&format!("XIRR(A1:A{last},B1:B{last})"), &data);
                assert_approx(result, rate, 1e-8);
            }
        }
    }

    #[test]
    fn loops_over_billions_of_periods_do_not_start() {
        let snapshot = CellSnapshot::new("Sheet1".to_string());
        for formula in [
            "CUMIPMT(0.000000001,2000000000,1000,1,2000000000,0)",
            "CUMPRINC(0.000000001,2000000000,1000,1,2000000000,0)",
        ] {
            let result = evaluate(&parse_formula(formula).unwrap(), &snapshot);
            let is_error = result.is_err_and(|error| !matches!(error, Error::FormulaError(_)));
            assert!(is_error, "{formula}");
        }
    }

    #[test]
    fn fv_zero_rate() {
        assert_approx(eval("FV(0,10,-200)"), 2000.0, 0.01);
    }

    #[test]
    fn pv_basic() {
        assert_approx(eval("PV(0.08/12,20*12,500,0,0)"), -59777.1458, 0.01);
    }

    #[test]
    fn npv_basic() {
        let data = vec![
            ("Sheet1", 1, 1, CellValue::Number(-10000.0)),
            ("Sheet1", 1, 2, CellValue::Number(3000.0)),
            ("Sheet1", 1, 3, CellValue::Number(4200.0)),
            ("Sheet1", 1, 4, CellValue::Number(6800.0)),
        ];
        assert_approx(eval_with_data("NPV(0.1,A1:A4)", &data), 1188.4434, 0.01);
    }

    #[test]
    fn irr_basic() {
        let data = vec![
            ("Sheet1", 1, 1, CellValue::Number(-70000.0)),
            ("Sheet1", 1, 2, CellValue::Number(12000.0)),
            ("Sheet1", 1, 3, CellValue::Number(15000.0)),
            ("Sheet1", 1, 4, CellValue::Number(18000.0)),
            ("Sheet1", 1, 5, CellValue::Number(21000.0)),
            ("Sheet1", 1, 6, CellValue::Number(26000.0)),
        ];
        assert_approx(eval_with_data("IRR(A1:A6)", &data), 0.08663, 0.001);
    }

    #[test]
    fn irr_no_sign_change() {
        let data = vec![
            ("Sheet1", 1, 1, CellValue::Number(100.0)),
            ("Sheet1", 1, 2, CellValue::Number(200.0)),
        ];
        assert_eq!(
            eval_with_data("IRR(A1:A2)", &data),
            CellValue::Error("#NUM!".to_string())
        );
    }

    #[test]
    fn pmt_basic() {
        assert_approx(eval("PMT(0.08/12,10,10000)"), -1037.0321, 0.01);
    }

    #[test]
    fn pmt_zero_rate() {
        assert_approx(eval("PMT(0,10,10000)"), -1000.0, 0.01);
    }

    #[test]
    fn ipmt_basic() {
        assert_approx(eval("IPMT(0.1/12,1,36,8000)"), -66.6667, 0.01);
    }

    #[test]
    fn ipmt_invalid_period() {
        assert_eq!(
            eval("IPMT(0.1,0,36,8000)"),
            CellValue::Error("#NUM!".to_string())
        );
    }

    #[test]
    fn ppmt_basic() {
        let pmt = eval("PMT(0.1/12,36,8000)");
        let ipmt = eval("IPMT(0.1/12,1,36,8000)");
        let ppmt = eval("PPMT(0.1/12,1,36,8000)");
        if let (CellValue::Number(p), CellValue::Number(i), CellValue::Number(pp)) =
            (pmt, ipmt, ppmt)
        {
            assert!((p - i - pp).abs() < 0.01);
        } else {
            panic!("expected numbers");
        }
    }

    #[test]
    fn ipmt_and_ppmt_follow_payment_timing_schedules() {
        // Excel's IPMT documentation example: 10% annual rate paid monthly.
        let rate = 0.1 / 12.0;
        for (payment_type, expected_interest) in [
            (0, [-8.3333333333, -5.5785756372, -2.8008616270]),
            (1, [0.0, -5.5324717063, -2.7777140102]),
        ] {
            let pmt = eval(&format!("PMT({rate},3,1000,0,{payment_type})"));
            let CellValue::Number(pmt) = pmt else {
                panic!("PMT should return a number");
            };
            for (index, expected) in expected_interest.into_iter().enumerate() {
                let per = index + 1;
                let ipmt = eval(&format!("IPMT({rate},{per},3,1000,0,{payment_type})"));
                let ppmt = eval(&format!("PPMT({rate},{per},3,1000,0,{payment_type})"));
                assert_approx(ipmt.clone(), expected, 1e-8);
                let (CellValue::Number(ipmt), CellValue::Number(ppmt)) = (ipmt, ppmt) else {
                    panic!("IPMT and PPMT should return numbers");
                };
                assert!((pmt - ipmt - ppmt).abs() < 1e-8);
            }
        }
    }

    #[test]
    fn beginning_of_period_cumulative_interest_and_principal_match_schedule() {
        let rate = 0.1 / 12.0;
        let cumulative_interest = eval(&format!("CUMIPMT({rate},3,1000,1,3,1)"));
        let cumulative_principal = eval(&format!("CUMPRINC({rate},3,1000,1,3,1)"));
        assert_approx(cumulative_interest, -8.3101857166, 1e-8);
        assert_approx(cumulative_principal, -1000.0, 1e-8);
    }

    #[test]
    fn rate_basic() {
        assert_approx(eval("RATE(48,-200,8000)"), 0.007701, 0.0001);
    }

    #[test]
    fn nper_basic() {
        assert_approx(eval("NPER(0.01,-100,1000)"), 10.5886, 0.01);
    }

    #[test]
    fn nper_zero_rate() {
        assert_approx(eval("NPER(0,-100,1000)"), 10.0, 0.01);
    }

    #[test]
    fn db_basic() {
        assert_approx(eval("DB(1000000,100000,6,1,7)"), 186083.3333, 0.01);
    }

    #[test]
    fn ddb_basic() {
        assert_approx(eval("DDB(2400,300,10,1)"), 480.0, 0.01);
    }

    #[test]
    fn ddb_later_period() {
        assert_approx(eval("DDB(2400,300,10,2)"), 384.0, 0.01);
    }

    #[test]
    fn sln_basic() {
        assert_approx(eval("SLN(30000,7500,10)"), 2250.0, 0.01);
    }

    #[test]
    fn sln_zero_life() {
        assert_eq!(
            eval("SLN(30000,7500,0)"),
            CellValue::Error("#DIV/0!".to_string())
        );
    }

    #[test]
    fn syd_basic() {
        assert_approx(eval("SYD(30000,7500,10,1)"), 4090.9091, 0.01);
    }

    #[test]
    fn syd_last_period() {
        assert_approx(eval("SYD(30000,7500,10,10)"), 409.0909, 0.01);
    }

    #[test]
    fn effect_basic() {
        assert_approx(eval("EFFECT(0.0525,4)"), 0.053543, 0.0001);
    }

    #[test]
    fn effect_invalid() {
        assert_eq!(
            eval("EFFECT(-0.01,4)"),
            CellValue::Error("#NUM!".to_string())
        );
    }

    #[test]
    fn nominal_basic() {
        assert_approx(eval("NOMINAL(0.053543,4)"), 0.0525, 0.0001);
    }

    #[test]
    fn dollarde_basic() {
        assert_approx(eval("DOLLARDE(1.02,16)"), 1.125, 0.001);
    }

    #[test]
    fn dollarfr_basic() {
        assert_approx(eval("DOLLARFR(1.125,16)"), 1.02, 0.001);
    }

    #[test]
    fn cumipmt_basic() {
        assert_approx(eval("CUMIPMT(0.09/12,30*12,125000,1,1,0)"), -937.5, 0.01);
    }

    #[test]
    fn cumprinc_basic() {
        assert_approx(eval("CUMPRINC(0.09/12,30*12,125000,1,1,0)"), -68.2782, 0.01);
    }

    /// Cash flows of the XNPV and XIRR tests as (amount, date serial).
    const DATED_FLOWS: [(f64, f64); 5] = [
        (-10000.0, 39448.0),
        (2750.0, 39508.0),
        (4250.0, 39600.0),
        (3250.0, 39692.0),
        (2750.0, 39783.0),
    ];

    /// Sum of the flows discounted to the first date, from the definition.
    fn discounted_flows(rate: f64) -> f64 {
        DATED_FLOWS
            .iter()
            .map(|(amount, date)| {
                let years = (date - DATED_FLOWS[0].1) / 365.0;
                amount * (-years * (1.0 + rate).ln()).exp()
            })
            .sum()
    }

    /// Evaluate `formula` with the amounts in column A and dates in column B.
    fn eval_dated_flows(formula: &str) -> f64 {
        let data: Vec<_> = (1..)
            .zip(DATED_FLOWS)
            .flat_map(|(row, (amount, date))| {
                [
                    ("Sheet1", 1, row, CellValue::Number(amount)),
                    ("Sheet1", 2, row, CellValue::Number(date)),
                ]
            })
            .collect();
        match eval_with_data(formula, &data) {
            CellValue::Number(value) => value,
            other => panic!("expected number, got {other:?}"),
        }
    }

    #[test]
    fn xnpv_basic() {
        let npv = eval_dated_flows("XNPV(0.09,A1:A5,B1:B5)");
        let expected = discounted_flows(0.09);
        assert!((npv - expected).abs() < 1e-9, "got {npv}, not {expected}");
    }

    #[test]
    fn xirr_basic() {
        let irr = eval_dated_flows("XIRR(A1:A5,B1:B5)");
        // The value falls as the rate rises, so bisection finds the root.
        let (mut low, mut high) = (0.0, 1.0);
        assert!(discounted_flows(low) > 0.0 && discounted_flows(high) < 0.0);
        for _ in 0..60 {
            let middle = (low + high) / 2.0;
            if discounted_flows(middle) > 0.0 {
                low = middle;
            } else {
                high = middle;
            }
        }
        assert!((irr - low).abs() < 1e-9, "got {irr}, not {low}");
    }
}
