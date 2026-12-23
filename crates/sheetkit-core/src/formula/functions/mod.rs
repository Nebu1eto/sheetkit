//! Built-in Excel function dispatch.
//!
//! Resolves a function name to its implementation and to how the evaluator
//! treats its arguments, and provides helper utilities used by individual
//! function implementations.

pub(crate) mod conversion;
pub mod date_time;
#[cfg(test)]
pub(crate) mod dense_reference;
pub mod engineering;
pub mod financial;
pub mod information;
pub mod logical;
pub mod lookup;
pub mod math;
pub(crate) mod reads;
pub mod statistical;
pub mod text;

use std::borrow::Cow;
use std::cmp::Ordering;

use crate::cell::CellValue;
use crate::date_serial::DateSystem;
use crate::error::{Error, Result};
use crate::formula::ast::{CellReference, Expr};
use crate::formula::eval::{
    coerce_to_bool, coerce_to_string, compare_numbers, compare_text, finite_number,
    range_allocation_error, range_area, settled_sum, split_gaps, CellArea, CountNumbersSink,
    ErrorArguments, Evaluator, RangeView, ScalarRange, EMPTY_CELL,
};
use crate::utils::constants::{MAX_COLUMNS, MAX_ROWS};
use crate::utils::decimal::snap15;

/// Signature for a built-in function implementation.
///
/// Functions receive unevaluated argument expressions and a mutable evaluator,
/// allowing short-circuit evaluation (e.g., IF) and range expansion (e.g., SUM).
/// An `Err` that maps to a cell error becomes that error value when the
/// evaluator called the function.
pub type FunctionFn = fn(&[Expr], &mut Evaluator) -> Result<CellValue>;

/// A built-in function and how the evaluator treats its arguments.
#[derive(Clone, Copy)]
pub(crate) struct Builtin {
    pub(crate) func: FunctionFn,
    /// How a direct argument reads a range where one value is expected.
    pub(crate) ranges: ScalarRange,
    /// Whether an error among the arguments is the result.
    pub(crate) errors: ErrorArguments,
}

/// The name of a function without the prefixes that Excel stores for
/// functions newer than the file format, such as `_XLFN.IFS`. Expects an
/// uppercase name.
pub(crate) fn strip_function_prefix(name: &str) -> &str {
    let name = name.strip_prefix("_XLFN.").unwrap_or(name);
    name.strip_prefix("_XLWS.").unwrap_or(name)
}

/// Resolve a function name (case-insensitive, with or without the `_xlfn.`
/// and `_xlws.` prefixes) to its implementation.
/// Kept out of line so that its name match stays out of the frame of the
/// evaluator, which every nested function call repeats.
#[inline(never)]
pub(crate) fn resolve_function(name: &str) -> Option<Builtin> {
    // The parser stores names in uppercase.
    if name.bytes().any(|byte| byte.is_ascii_lowercase()) {
        return builtin(strip_function_prefix(&name.to_ascii_uppercase()));
    }
    builtin(strip_function_prefix(name))
}

/// Whether `name` is INDEX, whose call stands for a range, in every spelling
/// that [`resolve_function`] accepts.
#[inline]
pub(crate) fn is_index(name: &str) -> bool {
    /// Kept out of line for the frames of the evaluator.
    #[cold]
    #[inline(never)]
    fn is_prefixed_index(name: &str) -> bool {
        strip_function_prefix(&name.to_ascii_uppercase()) == "INDEX"
    }
    name.eq_ignore_ascii_case("INDEX") || name.starts_with('_') && is_prefixed_index(name)
}

/// The built-in function `name`, given in uppercase and without a prefix.
pub(crate) fn builtin(name: &str) -> Option<Builtin> {
    let func: Option<FunctionFn> = match name {
        "SUM" => Some(fn_sum),
        "AVERAGE" => Some(fn_average),
        "COUNT" => Some(fn_count),
        "COUNTA" => Some(fn_counta),
        "MIN" => Some(fn_min),
        "MAX" => Some(fn_max),
        "IF" => Some(fn_if),
        "ABS" => Some(fn_abs),
        "INT" => Some(fn_int),
        "ROUND" => Some(fn_round),
        "MOD" => Some(fn_mod),
        "POWER" => Some(fn_power),
        "SQRT" => Some(fn_sqrt),
        "LEN" => Some(fn_len),
        "LOWER" => Some(fn_lower),
        "UPPER" => Some(fn_upper),
        "TRIM" => Some(fn_trim),
        "LEFT" => Some(fn_left),
        "RIGHT" => Some(fn_right),
        "MID" => Some(fn_mid),
        "CONCATENATE" => Some(fn_concatenate),
        "AND" => Some(fn_and),
        "OR" => Some(fn_or),
        "NOT" => Some(fn_not),
        "ISNUMBER" => Some(fn_isnumber),
        "ISTEXT" => Some(fn_istext),
        "ISBLANK" => Some(fn_isblank),
        "ISERROR" => Some(fn_iserror),
        "VALUE" => Some(fn_value),
        "TEXT" => Some(fn_text),
        "SUMIF" => Some(math::fn_sumif),
        "SUMIFS" => Some(math::fn_sumifs),
        "ROUNDUP" => Some(math::fn_roundup),
        "ROUNDDOWN" => Some(math::fn_rounddown),
        "CEILING" => Some(math::fn_ceiling),
        "FLOOR" => Some(math::fn_floor),
        "SIGN" => Some(math::fn_sign),
        "RAND" => Some(math::fn_rand),
        "RANDBETWEEN" => Some(math::fn_randbetween),
        "PI" => Some(math::fn_pi),
        "LOG" => Some(math::fn_log),
        "LOG10" => Some(math::fn_log10),
        "LN" => Some(math::fn_ln),
        "EXP" => Some(math::fn_exp),
        "PRODUCT" => Some(math::fn_product),
        "QUOTIENT" => Some(math::fn_quotient),
        "FACT" => Some(math::fn_fact),
        "AVERAGEIF" => Some(statistical::fn_averageif),
        "AVERAGEIFS" => Some(statistical::fn_averageifs),
        "COUNTBLANK" => Some(statistical::fn_countblank),
        "COUNTIF" => Some(statistical::fn_countif),
        "COUNTIFS" => Some(statistical::fn_countifs),
        "MEDIAN" => Some(statistical::fn_median),
        "MODE" => Some(statistical::fn_mode),
        "LARGE" => Some(statistical::fn_large),
        "SMALL" => Some(statistical::fn_small),
        "RANK" => Some(statistical::fn_rank),
        "ISERR" => Some(information::fn_iserr),
        "ISNA" => Some(information::fn_isna),
        "ISLOGICAL" => Some(information::fn_islogical),
        "ISEVEN" => Some(information::fn_iseven),
        "ISODD" => Some(information::fn_isodd),
        "TYPE" => Some(information::fn_type),
        "N" => Some(information::fn_n),
        "NA" => Some(information::fn_na),
        "ERROR.TYPE" => Some(information::fn_error_type),
        "CONCAT" => Some(text::fn_concat),
        "FIND" => Some(text::fn_find),
        "SEARCH" => Some(text::fn_search),
        "SUBSTITUTE" => Some(text::fn_substitute),
        "REPLACE" => Some(text::fn_replace),
        "REPT" => Some(text::fn_rept),
        "EXACT" => Some(text::fn_exact),
        "T" => Some(text::fn_t),
        "PROPER" => Some(text::fn_proper),
        "TRUE" => Some(logical::fn_true),
        "FALSE" => Some(logical::fn_false),
        "IFERROR" => Some(logical::fn_iferror),
        "IFNA" => Some(logical::fn_ifna),
        "IFS" => Some(logical::fn_ifs),
        "SWITCH" => Some(logical::fn_switch),
        "XOR" => Some(logical::fn_xor),
        "DATE" => Some(date_time::fn_date),
        "TODAY" => Some(date_time::fn_today),
        "NOW" => Some(date_time::fn_now),
        "YEAR" => Some(date_time::fn_year),
        "MONTH" => Some(date_time::fn_month),
        "DAY" => Some(date_time::fn_day),
        "HOUR" => Some(date_time::fn_hour),
        "MINUTE" => Some(date_time::fn_minute),
        "SECOND" => Some(date_time::fn_second),
        "DATEDIF" => Some(date_time::fn_datedif),
        "EDATE" => Some(date_time::fn_edate),
        "EOMONTH" => Some(date_time::fn_eomonth),
        "DATEVALUE" => Some(date_time::fn_datevalue),
        "WEEKDAY" => Some(date_time::fn_weekday),
        "WEEKNUM" => Some(date_time::fn_weeknum),
        "NETWORKDAYS" => Some(date_time::fn_networkdays),
        "WORKDAY" => Some(date_time::fn_workday),
        "VLOOKUP" => Some(lookup::fn_vlookup),
        "HLOOKUP" => Some(lookup::fn_hlookup),
        "INDEX" => Some(lookup::fn_index),
        "MATCH" => Some(lookup::fn_match),
        "LOOKUP" => Some(lookup::fn_lookup),
        "ROW" => Some(lookup::fn_row),
        "COLUMN" => Some(lookup::fn_column),
        "ROWS" => Some(lookup::fn_rows),
        "COLUMNS" => Some(lookup::fn_columns),
        "CHOOSE" => Some(lookup::fn_choose),
        "ADDRESS" => Some(lookup::fn_address),
        "FV" => Some(financial::fn_fv),
        "PV" => Some(financial::fn_pv),
        "NPV" => Some(financial::fn_npv),
        "IRR" => Some(financial::fn_irr),
        "PMT" => Some(financial::fn_pmt),
        "IPMT" => Some(financial::fn_ipmt),
        "PPMT" => Some(financial::fn_ppmt),
        "RATE" => Some(financial::fn_rate),
        "NPER" => Some(financial::fn_nper),
        "DB" => Some(financial::fn_db),
        "DDB" => Some(financial::fn_ddb),
        "SLN" => Some(financial::fn_sln),
        "SYD" => Some(financial::fn_syd),
        "EFFECT" => Some(financial::fn_effect),
        "NOMINAL" => Some(financial::fn_nominal),
        "DOLLARDE" => Some(financial::fn_dollarde),
        "DOLLARFR" => Some(financial::fn_dollarfr),
        "CUMIPMT" => Some(financial::fn_cumipmt),
        "CUMPRINC" => Some(financial::fn_cumprinc),
        "XNPV" => Some(financial::fn_xnpv),
        "XIRR" => Some(financial::fn_xirr),
        "BIN2DEC" => Some(engineering::fn_bin2dec),
        "BIN2HEX" => Some(engineering::fn_bin2hex),
        "BIN2OCT" => Some(engineering::fn_bin2oct),
        "DEC2BIN" => Some(engineering::fn_dec2bin),
        "DEC2HEX" => Some(engineering::fn_dec2hex),
        "DEC2OCT" => Some(engineering::fn_dec2oct),
        "HEX2BIN" => Some(engineering::fn_hex2bin),
        "HEX2DEC" => Some(engineering::fn_hex2dec),
        "HEX2OCT" => Some(engineering::fn_hex2oct),
        "OCT2BIN" => Some(engineering::fn_oct2bin),
        "OCT2DEC" => Some(engineering::fn_oct2dec),
        "OCT2HEX" => Some(engineering::fn_oct2hex),
        "DELTA" => Some(engineering::fn_delta),
        "GESTEP" => Some(engineering::fn_gestep),
        "ERF" => Some(engineering::fn_erf),
        "ERFC" => Some(engineering::fn_erfc),
        "COMPLEX" => Some(engineering::fn_complex),
        "IMREAL" => Some(engineering::fn_imreal),
        "IMAGINARY" => Some(engineering::fn_imaginary),
        "IMABS" => Some(engineering::fn_imabs),
        "IMARGUMENT" => Some(engineering::fn_imargument),
        "IMCONJUGATE" => Some(engineering::fn_imconjugate),
        "IMSUM" => Some(engineering::fn_imsum),
        "IMSUB" => Some(engineering::fn_imsub),
        "IMPRODUCT" => Some(engineering::fn_improduct),
        "IMDIV" => Some(engineering::fn_imdiv),
        "IMPOWER" => Some(engineering::fn_impower),
        "IMSQRT" => Some(engineering::fn_imsqrt),
        "CONVERT" => Some(engineering::fn_convert),
        "BESSELI" => Some(engineering::fn_besseli),
        "BESSELJ" => Some(engineering::fn_besselj),
        "BESSELK" => Some(engineering::fn_besselk),
        "BESSELY" => Some(engineering::fn_bessely),
        _ => None,
    };
    Some(Builtin {
        func: func?,
        ranges: scalar_ranges(name),
        errors: error_arguments(name),
    })
}

/// What an error among the arguments of the function `name` (uppercase)
/// does. Unless listed here, the first one that the function evaluates is
/// the result.
fn error_arguments(name: &str) -> ErrorArguments {
    match name {
        // Functions that inspect or replace errors.
        "ERROR.TYPE" | "IFERROR" | "IFNA" | "ISBLANK" | "ISERR" | "ISERROR" | "ISLOGICAL"
        | "ISNA" | "ISNUMBER" | "ISTEXT" | "TYPE" => ErrorArguments::Receive,
        // Counts take errors as values, and criteria match error cells.
        "AVERAGEIF" | "AVERAGEIFS" | "COUNT" | "COUNTA" | "COUNTBLANK" | "COUNTIF" | "COUNTIFS"
        | "SUMIF" | "SUMIFS" => ErrorArguments::Receive,
        // Aggregates that do not go through `Evaluator::collect_numbers`.
        "AND" | "IMPRODUCT" | "IMSUM" | "LARGE" | "OR" | "RANK" | "SMALL" | "XOR" => {
            ErrorArguments::PropagateRanges
        }
        _ => ErrorArguments::Propagate,
    }
}

/// How the direct arguments of the function `name` (uppercase) read a
/// multi-cell range where one value is expected, as Excel calculates a
/// formula stored in a cell.
fn scalar_ranges(name: &str) -> ScalarRange {
    match name {
        "N" | "T" => ScalarRange::FirstCell,
        // Analysis ToolPak functions take references and accept one cell
        // only; their range parameters read ranges directly.
        "BESSELI" | "BESSELJ" | "BESSELK" | "BESSELY" | "BIN2DEC" | "BIN2HEX" | "BIN2OCT"
        | "COMPLEX" | "CONVERT" | "CUMIPMT" | "CUMPRINC" | "DEC2BIN" | "DEC2HEX" | "DEC2OCT"
        | "DELTA" | "DOLLARDE" | "DOLLARFR" | "EDATE" | "EFFECT" | "EOMONTH" | "ERF" | "ERFC"
        | "GESTEP" | "HEX2BIN" | "HEX2DEC" | "HEX2OCT" | "IMABS" | "IMAGINARY" | "IMARGUMENT"
        | "IMCONJUGATE" | "IMDIV" | "IMPOWER" | "IMREAL" | "IMSQRT" | "IMSUB" | "ISEVEN"
        | "ISODD" | "NETWORKDAYS" | "NOMINAL" | "OCT2BIN" | "OCT2DEC" | "OCT2HEX" | "QUOTIENT"
        | "RANDBETWEEN" | "WEEKNUM" | "WORKDAY" | "XIRR" | "XNPV" => ScalarRange::Reject,
        _ => ScalarRange::Intersect,
    }
}

/// What a parameter that reads a whole range does with it.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum RangeParameter {
    /// Computes one value from its cells.
    Cells,
    /// Looks values up in it. SheetKit accepts nothing but a range here;
    /// Excel also accepts one cell and an array that it calculates.
    Table,
    /// Computes one value from its cells, or from an array that Excel
    /// calculates when the argument is an expression over ranges.
    Array,
    /// Reads its position: the result is an array in an array formula.
    Position,
}

/// How the parameter `index` of the function `name` (uppercase) reads a
/// range, or `None` when it takes one value.
pub(crate) fn range_parameter(name: &str, index: usize) -> Option<RangeParameter> {
    let (kind, reads_range) = match name {
        "AND" | "AVERAGE" | "CONCAT" | "COUNT" | "COUNTA" | "COUNTBLANK" | "IMPRODUCT"
        | "IMSUM" | "MAX" | "MEDIAN" | "MIN" | "OR" | "PRODUCT" | "SUM" | "XOR" => {
            (RangeParameter::Cells, true)
        }
        "COUNTIF" | "LARGE" | "SMALL" => (RangeParameter::Cells, index == 0),
        "COUNTIFS" => (RangeParameter::Cells, index.is_multiple_of(2)),
        "AVERAGEIF" | "SUMIF" => (RangeParameter::Cells, index != 1),
        "AVERAGEIFS" | "SUMIFS" => (RangeParameter::Cells, index == 0 || index % 2 == 1),
        "NPV" | "XNPV" => (RangeParameter::Cells, index >= 1),
        "XIRR" => (RangeParameter::Cells, index <= 1),
        "RANK" => (RangeParameter::Cells, index == 1),
        "NETWORKDAYS" | "WORKDAY" => (RangeParameter::Cells, index == 2),
        "HLOOKUP" | "MATCH" | "VLOOKUP" => (RangeParameter::Table, index == 1),
        "LOOKUP" => (RangeParameter::Table, index >= 1),
        "INDEX" => (RangeParameter::Table, index == 0),
        "COLUMNS" | "MODE" | "ROWS" => (RangeParameter::Array, true),
        "IRR" => (RangeParameter::Array, index == 0),
        "COLUMN" | "ROW" => (RangeParameter::Position, true),
        _ => return None,
    };
    reads_range.then_some(kind)
}

/// Whether the function `name` (uppercase) may return its argument `index` as
/// it is, so that Excel passes a range on to the function around it.
pub(crate) fn may_return_argument(name: &str, index: usize) -> bool {
    match name {
        "CHOOSE" | "IF" | "SWITCH" => index >= 1,
        "IFS" => index % 2 == 1,
        _ => false,
    }
}

/// Verify that `args` has between `min` and `max` entries (inclusive).
pub fn check_arg_count(name: &str, args: &[Expr], min: usize, max: usize) -> Result<()> {
    if args.len() < min || args.len() > max {
        let expected = if min == max {
            format!("{min}")
        } else {
            format!("{min}..{max}")
        };
        return Err(Error::WrongArgCount {
            name: name.to_string(),
            expected,
            got: args.len(),
        });
    }
    Ok(())
}

fn finite_number_or_num_error(value: f64) -> Result<CellValue> {
    Ok(finite_number(value))
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum CriteriaOp {
    Eq,
    Ne,
    Lt,
    Gt,
    Le,
    Ge,
}

impl CriteriaOp {
    /// Whether a cell that compares to the operand as `ordering` matches.
    fn accepts(self, ordering: Ordering) -> bool {
        match self {
            Self::Eq => ordering.is_eq(),
            Self::Ne => ordering.is_ne(),
            Self::Lt => ordering.is_lt(),
            Self::Gt => ordering.is_gt(),
            Self::Le => ordering.is_le(),
            Self::Ge => ordering.is_ge(),
        }
    }
}

/// A criteria string split and number-parsed once, so matching a range costs
/// work proportional to each cell rather than to the criterion.
///
/// Criteria format: ">5", "<=10", "<>text", "=exact", plain "text".
pub(crate) struct PreparedCriteria<'a> {
    text: Cow<'a, str>,
    op: CriteriaOp,
    /// Byte offset of the operand after the operator prefix.
    operand_start: usize,
    /// The operand as a number, or as the serial of the date it spells.
    number: Option<f64>,
    /// The operand as a logical value.
    logical: Option<bool>,
    /// `=` or `<>` with `*`, `?`, or `~` in the operand.
    wildcard: bool,
    ascii: bool,
    prepaid_match_bytes: u64,
}

impl<'a> PreparedCriteria<'a> {
    fn new(text: Cow<'a, str>, prepaid_match_bytes: u64, date_system: DateSystem) -> Self {
        let (op, operand_start) = if text.starts_with("<=") {
            (CriteriaOp::Le, 2)
        } else if text.starts_with(">=") {
            (CriteriaOp::Ge, 2)
        } else if text.starts_with("<>") {
            (CriteriaOp::Ne, 2)
        } else if text.starts_with('<') {
            (CriteriaOp::Lt, 1)
        } else if text.starts_with('>') {
            (CriteriaOp::Gt, 1)
        } else if text.starts_with('=') {
            (CriteriaOp::Eq, 1)
        } else {
            (CriteriaOp::Eq, 0)
        };
        let operand = &text[operand_start..];
        // "NaN" and "inf" are text, although `f64` parses them.
        let number = conversion::plain_number(operand)
            .or_else(|| date_time::date_text_serial(operand, date_system));
        let wildcard =
            matches!(op, CriteriaOp::Eq | CriteriaOp::Ne) && operand.contains(['*', '?', '~']);
        let logical = text_logical(operand);
        let ascii = operand.is_ascii();
        Self {
            text,
            op,
            operand_start,
            number,
            logical,
            wildcard,
            ascii,
            prepaid_match_bytes,
        }
    }

    fn operand(&self) -> &str {
        &self.text[self.operand_start..]
    }
}

/// The number that a cell compares to a numeric criterion as, or `None`. Text
/// counts only when it is written as a plain number.
fn criteria_number(value: &CellValue) -> Option<f64> {
    match value {
        CellValue::Number(n) | CellValue::Date(n) => Some(*n),
        CellValue::Bool(truth) => Some(f64::from(u8::from(*truth))),
        CellValue::Empty | CellValue::Formula { result: None, .. } => Some(0.0),
        CellValue::Formula {
            result: Some(inner),
            ..
        } => criteria_number(inner),
        CellValue::String(text) => conversion::plain_number(text),
        CellValue::RichString(_) => conversion::plain_number(&cell_value_as_text(value)),
        CellValue::Error(_) => None,
    }
}

pub(crate) fn prepare_criteria(
    criteria_value: CellValue,
    ctx: &Evaluator,
) -> Result<PreparedCriteria<'static>> {
    let (text, prepaid_match_bytes) = cell_value_into_criteria_text(criteria_value, ctx)?;
    Ok(PreparedCriteria::new(
        Cow::Owned(text),
        prepaid_match_bytes,
        ctx.date_system(),
    ))
}

/// Match one cell against prepared criteria.
///
/// Blank cells follow Excel: the criterion `""` matches blank cells and
/// empty text, `"="` only blank cells, `"<>"` every cell that is not
/// blank, and a comparison without an operand nothing. With an operand, a
/// blank cell matches `<>` and nothing else; a wildcard operand still
/// charges its match work for it. A boolean likewise matches a numeric
/// operand only through `<>`, so that a blank criterion, which means 0,
/// does not match FALSE. An error cell equals only an operand that spells
/// its code; it matches no comparison and no wildcard. `<`, `>`, `<=`, and
/// `>=` match only cells of the type of the operand: a number, a logical
/// value, or text, the empty one included. Otherwise numbers
/// compare like [`compare_numbers`] when both sides parse as numbers, a date
/// operand being its serial, and text like [`compare_text`]. Wildcard
/// operands use Excel's `*`, `?`, and `~` rules and match only text, the
/// empty one included.
pub(crate) fn matches_prepared_criteria(
    cell_value: &CellValue,
    criteria: &PreparedCriteria<'_>,
    ctx: &Evaluator,
) -> Result<bool> {
    if criteria.text.is_empty() {
        return Ok(matches!(cell_value, CellValue::Empty) || is_empty_text(cell_value));
    }
    let blank = matches!(cell_value, CellValue::Empty);
    if criteria.operand_start == criteria.text.len() {
        return Ok(match criteria.op {
            CriteriaOp::Eq => blank,
            CriteriaOp::Ne => !blank,
            _ => false,
        });
    }
    if blank && !criteria.wildcard {
        return Ok(criteria.op == CriteriaOp::Ne);
    }
    if let Some(code) = error_code(cell_value) {
        let equal = !criteria.wildcard && compare_text(code, criteria.operand()).is_eq();
        return Ok(match criteria.op {
            CriteriaOp::Eq => equal,
            CriteriaOp::Ne => !equal,
            _ => false,
        });
    }

    let is_ordering = !matches!(criteria.op, CriteriaOp::Eq | CriteriaOp::Ne);
    if let Some(crn) = criteria.number {
        if matches!(cell_value, CellValue::Bool(_)) {
            return Ok(criteria.op == CriteriaOp::Ne);
        }
        if is_ordering && is_text(cell_value) {
            return Ok(false);
        }
        if let Some(cn) = criteria_number(cell_value) {
            return Ok(criteria.op.accepts(compare_numbers(cn, crn)));
        }
    }

    if is_ordering && criteria.number.is_none() {
        if let Some(operand) = criteria.logical {
            return Ok(match cell_value {
                CellValue::Bool(truth) => criteria.op.accepts(truth.cmp(&operand)),
                _ => false,
            });
        }
        if !is_text(cell_value) {
            return Ok(false);
        }
    }

    if criteria.wildcard {
        if !blank && !is_text(cell_value) {
            return Ok(criteria.op == CriteriaOp::Ne);
        }
        let (cell_text, prepaid_text_bytes) = cell_value_as_wildcard_text(cell_value, ctx)?;
        let prepaid_decode_bytes = criteria
            .prepaid_match_bytes
            .saturating_add(prepaid_text_bytes);
        let matched = wildcard_match_with_prepaid(
            cell_text.as_ref(),
            criteria.operand(),
            prepaid_decode_bytes,
            ctx,
        )?;
        return Ok(if blank {
            criteria.op == CriteriaOp::Ne
        } else if criteria.op == CriteriaOp::Eq {
            matched
        } else {
            !matched
        });
    }

    let cell_text = cell_value_as_text(cell_value);
    // Folding ASCII text keeps its length, so unequal lengths settle equality.
    if criteria.ascii
        && cell_text.len() != criteria.operand().len()
        && matches!(criteria.op, CriteriaOp::Eq | CriteriaOp::Ne)
        && cell_text.is_ascii()
    {
        return Ok(criteria.op == CriteriaOp::Ne);
    }
    Ok(criteria
        .op
        .accepts(compare_text(&cell_text, criteria.operand())))
}

/// What [`matches_prepared_criteria`] charges and returns for
/// [`CellValue::Empty`], computed without charging.
pub(crate) struct EmptyMatch {
    /// The two match-work amounts a wildcard criterion charges; `None` when
    /// the criterion charges nothing.
    charges: Option<[u64; 2]>,
    outcome: Result<bool>,
}

pub(crate) fn empty_cell_match(criteria: &PreparedCriteria<'_>) -> EmptyMatch {
    if criteria.text.is_empty() {
        return EmptyMatch {
            charges: None,
            outcome: Ok(true),
        };
    }
    if criteria.operand_start == criteria.text.len() {
        return EmptyMatch {
            charges: None,
            outcome: Ok(criteria.op == CriteriaOp::Eq),
        };
    }
    if criteria.wildcard {
        let pattern = criteria.operand();
        return EmptyMatch {
            charges: Some(wildcard_costs("", pattern, criteria.prepaid_match_bytes)),
            outcome: wildcard_run("", pattern).map(|_| criteria.op == CriteriaOp::Ne),
        };
    }
    EmptyMatch {
        charges: None,
        outcome: Ok(criteria.op == CriteriaOp::Ne),
    }
}

/// Matches runs of positions where every argument of a criteria function
/// reads `Empty`: the work of one position is computed once and charged for
/// the whole run.
pub(crate) struct EmptyGaps {
    /// Each criterion in order, with the length of its range.
    criteria: Vec<(u64, EmptyMatch)>,
    unit: Vec<u64>,
}

impl EmptyGaps {
    pub(crate) fn new() -> Self {
        Self {
            criteria: Vec::new(),
            unit: Vec::new(),
        }
    }

    /// Adds a criterion tested against a range of `range_len` positions.
    pub(crate) fn push(&mut self, range_len: u64, criteria: &PreparedCriteria<'_>) {
        self.criteria.push((range_len, empty_cell_match(criteria)));
    }

    /// Charges the matching work of the `len` positions from `start`, all
    /// empty in every argument, as the per-position loop would, and returns
    /// whether those positions match every criterion. Criteria are tested in
    /// order until one does not match; a position beyond a criterion's range
    /// does not match and charges nothing. An error of the matcher is
    /// returned after the work of the first position, where it occurs.
    pub(crate) fn matches(&mut self, ctx: &Evaluator, start: u64, len: u64) -> Result<bool> {
        let Self { criteria, unit } = self;
        unit.clear();
        let mut matched = true;
        for (range_len, empty) in criteria.iter_mut() {
            if start >= *range_len {
                matched = false;
                break;
            }
            if let Some(charges) = empty.charges {
                unit.extend_from_slice(&charges);
            }
            match &empty.outcome {
                Ok(true) => {}
                Ok(false) => {
                    matched = false;
                    break;
                }
                Err(_) => {
                    ctx.charge_match_work_repeated(unit, 1)?;
                    return std::mem::replace(&mut empty.outcome, Ok(false));
                }
            }
        }
        ctx.charge_match_work_repeated(unit, len)?;
        Ok(matched)
    }
}

/// Read an argument that may be a range: a range, or the cells that an INDEX
/// call selects, as a view, any other expression as a one-position view of
/// its value. An error in place of the reference, such as the #REF! of an
/// INDEX call outside its array or of a deleted range, is returned as `Err`.
/// Inlined into the functions, so that an argument nesting another call
/// recurses through one frame fewer.
#[inline(always)]
pub(crate) fn range_arg(arg: &Expr, ctx: &mut Evaluator) -> Result<RangeView> {
    let resolved = ctx.resolve_index(arg)?;
    match resolved.as_deref().unwrap_or(arg) {
        Expr::Range { start, end } => ctx.read_range(start, end),
        arg => match arg.error_code() {
            Some(code) => Err(Error::FormulaError(code.to_string())),
            None => Ok(RangeView::single(ctx.eval_expr(arg)?)),
        },
    }
}

/// The cells that SUMIF and AVERAGEIF read for `arg`, their last argument,
/// and a reference that names their sheet, or `None` when they read `arg` as
/// it is.
///
/// Excel uses only the top-left cell of a reference there and gives it the
/// shape of `criteria_range`, the first argument; INDEX calls in both must be
/// resolved.
pub(crate) fn value_area<'e>(
    arg: &'e Expr,
    criteria_range: &Expr,
) -> Result<Option<(&'e CellReference, CellArea)>> {
    let (start, end) = match arg {
        Expr::Range { start, end } => (start, end),
        Expr::CellRef(cell) => (cell, cell),
        _ => return Ok(None),
    };
    let Some(given) = range_area(start, end).filter(|area| area.min_row <= MAX_ROWS) else {
        return Ok(None);
    };
    let (width, height) = match criteria_range {
        Expr::Range { start, end } => {
            range_area(start, end).map_or((1, 1), |area| (area.width(), area.height()))
        }
        _ => (1, 1),
    };
    let area = resized_area(given, width, height)?;
    Ok((area != given).then_some((start, area)))
}

/// The area of `width` by `height` cells from the top-left cell of `given`.
/// Rows below the grid are left out, and so are columns beyond it when the area
/// has one row; otherwise such columns give #REF!.
pub(crate) fn resized_area(given: CellArea, width: u64, height: u64) -> Result<CellArea> {
    // Both ends stay far below the `u64` limit, and below `u32` once clamped.
    let last = |first: u32, count: u64| u64::from(first) + count.saturating_sub(1);
    let max_col = last(given.min_col, width);
    if max_col > u64::from(MAX_COLUMNS) && height > 1 {
        return Err(Error::FormulaError("#REF!".to_string()));
    }
    Ok(CellArea {
        max_col: max_col.min(u64::from(MAX_COLUMNS)) as u32,
        max_row: last(given.min_row, height).min(u64::from(MAX_ROWS)) as u32,
        ..given
    })
}

/// The expression that SUMIF and AVERAGEIF read in place of `arg`, their
/// last argument, or `None` to read `arg` itself: the cells of [`value_area`]
/// for `criteria_range`, the first argument with an INDEX call already
/// resolved.
pub(crate) fn value_range(
    arg: &Expr,
    criteria_range: &Expr,
    ctx: &mut Evaluator,
) -> Result<Option<Box<Expr>>> {
    let resolved = ctx.resolve_index(arg)?;
    let area = value_area(resolved.as_deref().unwrap_or(arg), criteria_range)?;
    let Some((origin, area)) = area else {
        return Ok(resolved);
    };
    Ok(Some(Box::new(lookup::area_range(origin, area)?)))
}

/// How many logical values the arguments of AND, OR, or XOR hold.
pub(crate) struct LogicalTally {
    pub(crate) trues: u64,
    pub(crate) falses: u64,
}

impl LogicalTally {
    fn count(&mut self, truth: bool) {
        if truth {
            self.trues += 1;
        } else {
            self.falses += 1;
        }
    }
}

/// The logical value of a cell that AND, OR, or XOR reads through a
/// reference, or `None` for the text and blank cells they ignore.
fn reference_logical(value: &CellValue) -> Option<bool> {
    match value {
        CellValue::Bool(truth) => Some(*truth),
        CellValue::Number(number) | CellValue::Date(number) => Some(*number != 0.0),
        CellValue::Formula {
            result: Some(result),
            ..
        } => reference_logical(result),
        _ => None,
    }
}

/// The logical value that `text` spells in any letter case.
fn text_logical(text: &str) -> Option<bool> {
    if text.eq_ignore_ascii_case("TRUE") {
        Some(true)
    } else if text.eq_ignore_ascii_case("FALSE") {
        Some(false)
    } else {
        None
    }
}

/// Counts the logical values of the arguments of AND, OR, or XOR, or returns
/// `None` when there is none.
///
/// Every argument is evaluated. Text in a reference is ignored, and so is text
/// given directly unless it spells TRUE or FALSE. The first error among the
/// arguments is returned as `Err`. Inlined into the functions, so that an
/// argument nesting another call recurses through one frame fewer.
#[inline(always)]
pub(crate) fn tally_logicals(args: &[Expr], ctx: &mut Evaluator) -> Result<Option<LogicalTally>> {
    let mut tally = LogicalTally {
        trues: 0,
        falses: 0,
    };
    for arg in args {
        let resolved = ctx.resolve_index(arg)?;
        match resolved.as_deref().unwrap_or(arg) {
            Expr::Range { start, end } => {
                let view = ctx.read_range(start, end)?;
                for truth in view.non_empty().filter_map(|(_, v)| reference_logical(v)) {
                    tally.count(truth);
                }
            }
            arg => {
                let value = ctx.eval_expr(arg)?;
                if matches!(arg, Expr::CellRef(_)) {
                    if let Some(truth) = reference_logical(&value) {
                        tally.count(truth);
                    }
                } else if is_text(&value) {
                    if let Some(truth) = text_logical(&cell_value_as_text(&value)) {
                        tally.count(truth);
                    }
                } else if !matches!(value, CellValue::Empty) {
                    tally.count(coerce_to_bool(&value)?);
                }
            }
        }
    }
    Ok((tally.trues + tally.falses > 0).then_some(tally))
}

/// One step of [`aligned_segments`].
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Segment {
    /// An offset where at least one argument holds a value.
    Point(u64),
    /// `len` offsets from `start` where every argument reads `Empty`. No
    /// argument's length falls inside a gap.
    Gap { start: u64, len: u64 },
}

/// Walks offsets `0..len` of views aligned by row-major offset, yielding
/// the offsets that hold a value in any view and the runs between them.
/// Costs the views' values times their number.
pub(crate) fn aligned_segments<'v>(views: &[&'v RangeView], len: u64) -> AlignedSegments<'v> {
    AlignedSegments {
        cursors: views.iter().map(|view| (view.entries(), 0)).collect(),
        ends: views.iter().map(|view| view.len()).collect(),
        position: 0,
        len,
        split: split_gaps(),
    }
}

/// Iterator of [`aligned_segments`].
pub(crate) struct AlignedSegments<'v> {
    cursors: Vec<(&'v [(u64, CellValue)], usize)>,
    ends: Vec<u64>,
    position: u64,
    len: u64,
    split: bool,
}

impl<'v> AlignedSegments<'v> {
    /// The value of view `view` at `offset`, the offset of the point just
    /// yielded, without a search.
    pub(crate) fn value(&self, view: usize, offset: u64) -> &'v CellValue {
        let (entries, cursor) = self.cursors[view];
        match entries.get(cursor) {
            Some((at, value)) if *at == offset => value,
            _ => &EMPTY_CELL,
        }
    }

    /// Whether the values at the point `index` of views `first..`, the
    /// criteria ranges, match their criteria, tested in order until one
    /// does not; a position beyond a range does not match.
    pub(crate) fn criteria_match(
        &self,
        first: usize,
        ranges: &[RangeView],
        criteria: &[PreparedCriteria<'_>],
        index: u64,
        ctx: &Evaluator,
    ) -> Result<bool> {
        for (view, (range, criteria)) in ranges.iter().zip(criteria).enumerate() {
            if index >= range.len() {
                return Ok(false);
            }
            if !matches_prepared_criteria(self.value(first + view, index), criteria, ctx)? {
                return Ok(false);
            }
        }
        Ok(true)
    }
}

impl Iterator for AlignedSegments<'_> {
    type Item = Segment;

    fn next(&mut self) -> Option<Segment> {
        let position = self.position;
        if position >= self.len {
            return None;
        }
        let mut next_value = self.len;
        for (entries, cursor) in &mut self.cursors {
            while entries.get(*cursor).is_some_and(|entry| entry.0 < position) {
                *cursor += 1;
            }
            if let Some(entry) = entries.get(*cursor) {
                next_value = next_value.min(entry.0);
            }
        }
        if next_value == position {
            self.position += 1;
            return Some(Segment::Point(position));
        }
        let mut end = next_value;
        for &view_end in &self.ends {
            if view_end > position && view_end < end {
                end = view_end;
            }
        }
        if self.split {
            end = position + 1;
        }
        self.position = end;
        Some(Segment::Gap {
            start: position,
            len: end - position,
        })
    }
}

/// Arguments of COUNTA, IMSUM and IMPRODUCT in order: a view for each range,
/// a one-position view for any other argument.
pub(crate) struct FlatArgs {
    segments: Vec<RangeView>,
}

impl FlatArgs {
    /// Evaluates the arguments in order. Inlined into the functions, so
    /// that an argument nesting another call recurses through one frame
    /// fewer.
    #[inline(always)]
    pub(crate) fn read(args: &[Expr], ctx: &mut Evaluator) -> Result<Self> {
        let mut segments = Vec::new();
        segments
            .try_reserve_exact(args.len())
            .map_err(|_| range_allocation_error())?;
        for arg in args {
            let resolved = ctx.resolve_index(arg)?;
            segments.push(match resolved.as_deref().unwrap_or(arg) {
                Expr::Range { start, end } => ctx.read_range(start, end)?,
                arg => RangeView::single(ctx.eval_expr(arg)?),
            });
        }
        Ok(Self { segments })
    }

    /// The non-empty values in argument order, row-major inside a range.
    pub(crate) fn values(&self) -> impl Iterator<Item = &CellValue> {
        self.segments
            .iter()
            .flat_map(|segment| segment.non_empty().map(|(_, value)| value))
    }

    /// Whether any position, of a range or a direct argument, is `Empty`.
    pub(crate) fn holds_empty(&self) -> bool {
        self.segments
            .iter()
            .any(|segment| segment.non_empty_count() < segment.len())
    }
}

/// Whether `value` is text without characters, such as a formula result
/// `""`; Excel's blank criteria and COUNTBLANK treat it like a blank cell.
pub(crate) fn is_empty_text(value: &CellValue) -> bool {
    match value {
        CellValue::String(text) => text.is_empty(),
        CellValue::RichString(runs) => runs.iter().all(|run| run.text.is_empty()),
        CellValue::Formula {
            result: Some(result),
            ..
        } => is_empty_text(result),
        _ => false,
    }
}

/// Whether `value` is a text cell, such as the ones a wildcard lookup reads.
pub(crate) fn is_text(value: &CellValue) -> bool {
    match value {
        CellValue::String(_) | CellValue::RichString(_) => true,
        CellValue::Formula {
            result: Some(result),
            ..
        } => is_text(result),
        _ => false,
    }
}

/// The pattern that the lookup value `value` gives an exact MATCH, VLOOKUP,
/// or HLOOKUP: text with `*`, `?`, or `~`. `None` for any other value, which
/// is compared as it is.
pub(crate) fn wildcard_pattern(value: &CellValue) -> Option<Cow<'_, str>> {
    is_text(value)
        .then(|| cell_value_as_text(value))
        .filter(|text| text.contains(['*', '?', '~']))
}

fn cell_value_as_text(value: &CellValue) -> Cow<'_, str> {
    match value {
        CellValue::String(text) | CellValue::Error(text) => Cow::Borrowed(text),
        CellValue::Formula {
            result: Some(result),
            ..
        } => cell_value_as_text(result),
        CellValue::Empty | CellValue::Formula { result: None, .. } => Cow::Borrowed(""),
        _ => Cow::Owned(coerce_to_string(value)),
    }
}

fn cell_value_into_criteria_text(value: CellValue, ctx: &Evaluator) -> Result<(String, u64)> {
    match value {
        CellValue::String(text) | CellValue::Error(text) => Ok((text, 0)),
        CellValue::Formula {
            result: Some(result),
            ..
        } => cell_value_into_criteria_text(*result, ctx),
        // A blank criterion, such as a reference to a blank cell, means 0.
        CellValue::Empty => Ok(("0".to_string(), 0)),
        CellValue::Formula { result: None, .. } => Ok((String::new(), 0)),
        CellValue::RichString(runs) => flatten_rich_text_with_budget(&runs, ctx),
        other => Ok((coerce_to_string(&other), 0)),
    }
}

/// The text that a wildcard pattern is matched against, with its bytes whose
/// decoding is charged already: rich text is charged while it is joined.
pub(crate) fn cell_value_as_wildcard_text<'a>(
    value: &'a CellValue,
    ctx: &Evaluator,
) -> Result<(Cow<'a, str>, u64)> {
    match value {
        CellValue::String(text) | CellValue::Error(text) => Ok((Cow::Borrowed(text), 0)),
        CellValue::Formula {
            result: Some(result),
            ..
        } => cell_value_as_wildcard_text(result, ctx),
        CellValue::Empty | CellValue::Formula { result: None, .. } => Ok((Cow::Borrowed(""), 0)),
        CellValue::RichString(runs) => {
            let (text, prepaid_bytes) = flatten_rich_text_with_budget(runs, ctx)?;
            Ok((Cow::Owned(text), prepaid_bytes))
        }
        other => Ok((Cow::Owned(coerce_to_string(other)), 0)),
    }
}

fn flatten_rich_text_with_budget(
    runs: &[crate::rich_text::RichTextRun],
    ctx: &Evaluator,
) -> Result<(String, u64)> {
    let byte_len = runs
        .iter()
        .try_fold(0usize, |total, run| total.checked_add(run.text.len()))
        .and_then(|len| u64::try_from(len).ok())
        .unwrap_or(u64::MAX);
    ctx.charge_match_work(byte_len)?;
    let capacity = usize::try_from(byte_len)
        .map_err(|_| Error::Internal("rich criteria length overflow".to_string()))?;
    let mut text = String::new();
    text.try_reserve_exact(capacity)
        .map_err(|_| Error::Internal("rich criteria allocation failed".to_string()))?;
    for run in runs {
        text.push_str(&run.text);
    }
    Ok((text, byte_len))
}

#[derive(Clone, Copy)]
enum WildcardToken {
    Star,
    AnyOne,
    Literal(char),
}

#[cfg(test)]
fn wildcard_match(text: &str, pattern: &str, ctx: &Evaluator) -> Result<bool> {
    wildcard_match_with_prepaid(text, pattern, 0, ctx)
}

/// Matches `text` against a wildcard `pattern` after charging the work, of
/// which decoding `prepaid_decode_bytes` bytes has been charged before.
pub(crate) fn wildcard_match_with_prepaid(
    text: &str,
    pattern: &str,
    prepaid_decode_bytes: u64,
    ctx: &Evaluator,
) -> Result<bool> {
    let [decode_work, table_work] = wildcard_costs(text, pattern, prepaid_decode_bytes);
    ctx.charge_match_work(decode_work)?;
    ctx.charge_match_work(table_work)?;
    wildcard_run(text, pattern)
}

/// The match work of one wildcard match, charged in this order: decoded
/// bytes beyond `prepaid_decode_bytes`, then matcher table cells.
fn wildcard_costs(text: &str, pattern: &str, prepaid_decode_bytes: u64) -> [u64; 2] {
    let decode_work = u64::try_from(text.len())
        .ok()
        .and_then(|text_bytes| {
            u64::try_from(pattern.len())
                .ok()
                .and_then(|pattern_bytes| text_bytes.checked_add(pattern_bytes))
        })
        .unwrap_or(u64::MAX);
    let text_len = u64::try_from(text.chars().count()).unwrap_or(u64::MAX);
    let pattern_len = wildcard_pattern_token_count(pattern);
    let work = text_len
        .checked_add(1)
        .and_then(|rows| {
            pattern_len
                .checked_add(1)
                .and_then(|cols| rows.checked_mul(cols))
        })
        .unwrap_or(u64::MAX);
    [decode_work.saturating_sub(prepaid_decode_bytes), work]
}

/// Match `text` against a wildcard `pattern` without charging.
fn wildcard_run(text: &str, pattern: &str) -> Result<bool> {
    let tokens = tokenize_wildcard_pattern(pattern)?;
    debug_assert_eq!(
        u64::try_from(tokens.len()).unwrap_or(u64::MAX),
        wildcard_pattern_token_count(pattern)
    );
    let row_len = tokens
        .len()
        .checked_add(1)
        .ok_or_else(|| Error::Internal("wildcard row length overflow".to_string()))?;
    let mut row = Vec::new();
    row.try_reserve_exact(row_len)
        .map_err(|_| Error::Internal("wildcard row allocation failed".to_string()))?;
    row.resize(row_len, false);
    row[0] = true;
    for index in 1..row_len {
        row[index] = matches!(tokens[index - 1], WildcardToken::Star) && row[index - 1];
    }

    for text_char in text.chars() {
        let mut diagonal = row[0];
        row[0] = false;
        for index in 1..row_len {
            let above = row[index];
            row[index] = match tokens[index - 1] {
                WildcardToken::Star => row[index - 1] || above,
                WildcardToken::AnyOne => diagonal,
                WildcardToken::Literal(pattern_char) => {
                    diagonal && chars_equal_case_insensitive(text_char, pattern_char)
                }
            };
            diagonal = above;
        }
    }

    Ok(row[row_len - 1])
}

pub(crate) fn wildcard_search(text: &str, pattern: &str, ctx: &Evaluator) -> Result<Option<usize>> {
    let decode_work = u64::try_from(text.len())
        .ok()
        .and_then(|text_bytes| {
            u64::try_from(pattern.len())
                .ok()
                .and_then(|pattern_bytes| text_bytes.checked_add(pattern_bytes))
        })
        .unwrap_or(u64::MAX);
    ctx.charge_match_work(decode_work)?;

    let text_len = u64::try_from(text.chars().count()).unwrap_or(u64::MAX);
    let pattern_len = wildcard_pattern_token_count(pattern);
    let work = text_len
        .checked_add(1)
        .and_then(|rows| {
            pattern_len
                .checked_add(1)
                .and_then(|cols| rows.checked_mul(cols))
        })
        .unwrap_or(u64::MAX);
    ctx.charge_match_work(work)?;

    let tokens = tokenize_wildcard_pattern(pattern)?;
    let row_len = tokens
        .len()
        .checked_add(1)
        .ok_or_else(|| Error::Internal("wildcard search row length overflow".to_string()))?;
    let mut row = Vec::new();
    row.try_reserve_exact(row_len)
        .map_err(|_| Error::Internal("wildcard search allocation failed".to_string()))?;
    row.resize(row_len, None);
    let mut next = Vec::new();
    next.try_reserve_exact(row_len)
        .map_err(|_| Error::Internal("wildcard search allocation failed".to_string()))?;
    next.resize(row_len, None);

    for (char_index, text_char) in text.chars().enumerate() {
        row[0] = Some(char_index);
        apply_wildcard_search_epsilon(&mut row, &tokens);
        if let Some(start) = row[row_len - 1] {
            return Ok(Some(start));
        }

        next.fill(None);
        for index in 1..row_len {
            next[index] = match tokens[index - 1] {
                WildcardToken::Star => row[index],
                WildcardToken::AnyOne => row[index - 1],
                WildcardToken::Literal(pattern_char) => {
                    row[index - 1].filter(|_| chars_equal_case_insensitive(text_char, pattern_char))
                }
            };
        }
        std::mem::swap(&mut row, &mut next);
    }

    row[0] = Some(usize::try_from(text_len).unwrap_or(usize::MAX));
    apply_wildcard_search_epsilon(&mut row, &tokens);
    Ok(row[row_len - 1])
}

fn apply_wildcard_search_epsilon(row: &mut [Option<usize>], tokens: &[WildcardToken]) {
    for index in 1..row.len() {
        if matches!(tokens[index - 1], WildcardToken::Star) {
            row[index] = match (row[index], row[index - 1]) {
                (Some(current), Some(candidate)) => Some(current.min(candidate)),
                (current @ Some(_), None) => current,
                (None, candidate) => candidate,
            };
        }
    }
}

fn wildcard_pattern_token_count(pattern: &str) -> u64 {
    let mut count = 0u64;
    let mut previous_was_star = false;
    let mut chars = pattern.chars().peekable();
    while let Some(ch) = chars.next() {
        let is_star = ch == '*';
        if ch == '~' && matches!(chars.peek(), Some('*' | '?' | '~')) {
            chars.next();
        }
        if is_star && previous_was_star {
            continue;
        }
        count = count.saturating_add(1);
        previous_was_star = is_star;
    }
    count
}

fn tokenize_wildcard_pattern(pattern: &str) -> Result<Vec<WildcardToken>> {
    let mut tokens = Vec::new();
    tokens
        .try_reserve_exact(pattern.len())
        .map_err(|_| Error::Internal("wildcard pattern allocation failed".to_string()))?;
    let mut chars = pattern.chars().peekable();
    while let Some(ch) = chars.next() {
        let token = match ch {
            '*' => WildcardToken::Star,
            '?' => WildcardToken::AnyOne,
            '~' => match chars.peek().copied() {
                Some(next @ ('*' | '?' | '~')) => {
                    chars.next();
                    WildcardToken::Literal(next)
                }
                _ => WildcardToken::Literal('~'),
            },
            literal => WildcardToken::Literal(literal),
        };
        if matches!(token, WildcardToken::Star)
            && matches!(tokens.last(), Some(WildcardToken::Star))
        {
            continue;
        }
        tokens.push(token);
    }
    Ok(tokens)
}

fn chars_equal_case_insensitive(left: char, right: char) -> bool {
    left.to_lowercase().eq(right.to_lowercase())
}

/// Expand a single argument expression into a flat list of CellValues.
#[deprecated(
    since = "1.3.0",
    note = "not used by SheetKit itself; planned for removal in 2.0"
)]
pub fn collect_criteria_range_values(arg: &Expr, ctx: &mut Evaluator) -> Result<Vec<CellValue>> {
    match arg {
        Expr::Range { start, end } => ctx.expand_range(start, end),
        _ => {
            let v = ctx.eval_expr(arg)?;
            Ok(vec![v])
        }
    }
}

/// Return the error value carried by `value`, looking through a cached
/// formula result.
pub(crate) fn error_value(value: &CellValue) -> Option<CellValue> {
    error_code(value).map(|code| CellValue::Error(code.to_string()))
}

/// The code of the error value carried by `value`, as [`error_value`] finds
/// it.
fn error_code(value: &CellValue) -> Option<&str> {
    match value {
        CellValue::Error(code) => Some(code),
        CellValue::Formula {
            result: Some(inner),
            ..
        } => error_code(inner),
        _ => None,
    }
}

/// Evaluate a text argument.
///
/// Returns `Ok(Err(error))` when the argument is an error value so the caller
/// can propagate it instead of measuring or slicing the error text.
/// Inlined into the functions, so that an argument nesting another call
/// recurses through one frame fewer.
#[inline(always)]
pub(crate) fn eval_text_arg(
    expr: &Expr,
    ctx: &mut Evaluator,
) -> Result<std::result::Result<String, CellValue>> {
    let value = ctx.eval_expr(expr)?;
    Ok(match error_value(&value) {
        Some(error) => Err(error),
        None => Ok(coerce_to_string(&value)),
    })
}

/// Check a text value of `bytes` UTF-8 bytes against the formula output
/// limits before it is built.
pub(crate) fn check_text_bytes(ctx: &Evaluator, bytes: usize) -> Result<()> {
    ctx.check_output_bytes(u64::try_from(bytes).unwrap_or(u64::MAX))
}

/// Return `text` as a string result after checking it against the formula
/// output limits; for builders whose size is bounded by their inputs.
pub(crate) fn finished_text(ctx: &Evaluator, text: String) -> Result<CellValue> {
    check_text_bytes(ctx, text.len())?;
    Ok(CellValue::String(text))
}

// -- Aggregate functions --

/// The sum of `numbers`, 0 when there are none; `Iterator::sum` starts at
/// -0.0. The last addition is settled by [`settled_sum`].
fn total(numbers: &[f64]) -> f64 {
    let Some((last, others)) = numbers.split_last() else {
        return 0.0;
    };
    let partial = others.iter().fold(0.0, |sum, number| sum + number);
    settled_sum(partial, *last)
}

fn fn_sum(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("SUM", args, 1, 255)?;
    let nums = ctx.collect_numbers(args)?;
    Ok(CellValue::Number(total(&nums)))
}

fn fn_average(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("AVERAGE", args, 1, 255)?;
    let nums = ctx.collect_numbers(args)?;
    if nums.is_empty() {
        return Ok(CellValue::Error("#DIV/0!".to_string()));
    }
    Ok(CellValue::Number(total(&nums) / nums.len() as f64))
}

/// COUNT(value1, ...) - counts numeric values.
///
/// Reference arguments, INDEX calls included, contribute only numeric cells. Direct arguments also
/// count booleans, omitted arguments, and text that converts to a finite
/// number; direct error values are not counted.
fn fn_count(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("COUNT", args, 1, 255)?;
    let mut count = 0u64;
    for arg in args {
        let resolved = ctx.resolve_index(arg)?;
        let arg = resolved.as_deref().unwrap_or(arg);
        match arg {
            Expr::Range { start, end } => {
                let mut numbers = CountNumbersSink(0);
                ctx.read_range_into(start, end, &mut numbers)?;
                count += numbers.0;
            }
            Expr::CellRef(_) => {
                let v = ctx.eval_expr(arg)?;
                count += u64::from(crate::formula::eval::reference_number(&v).is_some());
            }
            _ => {
                let v = ctx.eval_expr(arg)?;
                let counted =
                    !matches!(v, CellValue::Error(_)) && ctx.number(&v).is_ok_and(f64::is_finite);
                count += u64::from(counted);
            }
        }
    }
    Ok(CellValue::Number(count as f64))
}

fn fn_counta(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("COUNTA", args, 1, 255)?;
    let count = FlatArgs::read(args, ctx)?.values().count();
    Ok(CellValue::Number(count as f64))
}

fn fn_min(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("MIN", args, 1, 255)?;
    let nums = ctx.collect_numbers(args)?;
    if nums.is_empty() {
        return Ok(CellValue::Number(0.0));
    }
    let min = nums.iter().copied().fold(f64::INFINITY, f64::min);
    Ok(CellValue::Number(min))
}

fn fn_max(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("MAX", args, 1, 255)?;
    let nums = ctx.collect_numbers(args)?;
    if nums.is_empty() {
        return Ok(CellValue::Number(0.0));
    }
    let max = nums.iter().copied().fold(f64::NEG_INFINITY, f64::max);
    Ok(CellValue::Number(max))
}

// -- Logical functions --

fn fn_if(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("IF", args, 1, 3)?;
    let cond = ctx.eval_expr(&args[0])?;
    let truth = crate::formula::eval::coerce_to_bool(&cond)?;
    if truth {
        if args.len() > 1 {
            ctx.eval_expr(&args[1])
        } else {
            Ok(CellValue::Bool(true))
        }
    } else if args.len() > 2 {
        ctx.eval_expr(&args[2])
    } else {
        Ok(CellValue::Bool(false))
    }
}

/// AND(logical1, ...) - TRUE when no logical value is FALSE; see
/// [`tally_logicals`] for the values it reads.
fn fn_and(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("AND", args, 1, 255)?;
    Ok(match tally_logicals(args, ctx)? {
        Some(tally) => CellValue::Bool(tally.falses == 0),
        None => CellValue::Error("#VALUE!".to_string()),
    })
}

/// OR(logical1, ...) - TRUE when any logical value is TRUE; reads its
/// arguments as AND does.
fn fn_or(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("OR", args, 1, 255)?;
    Ok(match tally_logicals(args, ctx)? {
        Some(tally) => CellValue::Bool(tally.trues > 0),
        None => CellValue::Error("#VALUE!".to_string()),
    })
}

fn fn_not(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("NOT", args, 1, 1)?;
    let v = ctx.eval_expr(&args[0])?;
    let b = crate::formula::eval::coerce_to_bool(&v)?;
    Ok(CellValue::Bool(!b))
}

// -- Math functions --

fn fn_abs(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ABS", args, 1, 1)?;
    let v = ctx.eval_expr(&args[0])?;
    let n = ctx.number(&v)?;
    Ok(CellValue::Number(n.abs()))
}

/// INT(number) - rounds the 15-digit decimal value of the number down.
fn fn_int(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("INT", args, 1, 1)?;
    let v = ctx.eval_expr(&args[0])?;
    let n = ctx.number(&v)?;
    // From 10^15 on, 15 digits do not reach the ones.
    let snapped = if n.abs() < 1e15 { snap15(n) } else { n };
    Ok(CellValue::Number(snapped.floor()))
}

fn fn_round(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ROUND", args, 2, 2)?;
    let v = ctx.eval_expr(&args[0])?;
    let d = ctx.eval_expr(&args[1])?;
    let n = ctx.number(&v)?;
    let digits = ctx.number(&d)?;
    Ok(math::round_to_digits(n, digits, math::RoundMode::Nearest))
}

/// Quotient from which on MOD gives #NUM!, as in Excel.
const MOD_QUOTIENT_LIMIT: f64 = 1_125_900_000_000.0;

/// MOD(number, divisor) - the exact remainder of the two `f64` values, moved
/// to the sign of the divisor.
fn fn_mod(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("MOD", args, 2, 2)?;
    let a = ctx.eval_number(&args[0])?;
    let b = ctx.eval_number(&args[1])?;
    if b == 0.0 {
        return Ok(CellValue::Error("#DIV/0!".to_string()));
    }
    if (a / b).abs() >= MOD_QUOTIENT_LIMIT {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    let remainder = a % b;
    let is_opposite = remainder != 0.0 && (remainder < 0.0) != (b < 0.0);
    Ok(CellValue::Number(if is_opposite {
        remainder + b
    } else {
        remainder
    }))
}

fn fn_power(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("POWER", args, 2, 2)?;
    let base = ctx.eval_number(&args[0])?;
    let exp = ctx.eval_number(&args[1])?;
    Ok(crate::formula::eval::power(base, exp))
}

fn fn_sqrt(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("SQRT", args, 1, 1)?;
    let n = ctx.eval_number(&args[0])?;
    if n < 0.0 {
        return Ok(CellValue::Error("#NUM!".to_string()));
    }
    Ok(CellValue::Number(n.sqrt()))
}

// -- Text functions --

fn fn_len(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("LEN", args, 1, 1)?;
    let s = match eval_text_arg(&args[0], ctx)? {
        Ok(s) => s,
        Err(error) => return Ok(error),
    };
    Ok(CellValue::Number(s.chars().count() as f64))
}

fn fn_lower(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("LOWER", args, 1, 1)?;
    let s = match eval_text_arg(&args[0], ctx)? {
        Ok(s) => s,
        Err(error) => return Ok(error),
    };
    finished_text(ctx, s.to_lowercase())
}

fn fn_upper(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("UPPER", args, 1, 1)?;
    let s = match eval_text_arg(&args[0], ctx)? {
        Ok(s) => s,
        Err(error) => return Ok(error),
    };
    finished_text(ctx, s.to_uppercase())
}

/// TRIM(text) - removes the spaces (U+0020) at both ends and shortens runs of
/// them to one; other whitespace, such as line breaks, stays.
fn fn_trim(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("TRIM", args, 1, 1)?;
    let s = match eval_text_arg(&args[0], ctx)? {
        Ok(s) => s,
        Err(error) => return Ok(error),
    };
    let words: Vec<&str> = s.split(' ').filter(|word| !word.is_empty()).collect();
    let trimmed = words.join(" ");
    finished_text(ctx, trimmed)
}

fn fn_left(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("LEFT", args, 1, 2)?;
    let s = match eval_text_arg(&args[0], ctx)? {
        Ok(s) => s,
        Err(error) => return Ok(error),
    };
    let n = if args.len() > 1 {
        let count = ctx.eval_number(&args[1])?;
        let Some(count) = conversion::checked_trunc_count(count) else {
            return Ok(CellValue::Error("#VALUE!".to_string()));
        };
        count
    } else {
        1
    };
    let result: String = s.chars().take(n).collect();
    finished_text(ctx, result)
}

fn fn_right(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("RIGHT", args, 1, 2)?;
    let s = match eval_text_arg(&args[0], ctx)? {
        Ok(s) => s,
        Err(error) => return Ok(error),
    };
    let n = if args.len() > 1 {
        let count = ctx.eval_number(&args[1])?;
        let Some(count) = conversion::checked_trunc_count(count) else {
            return Ok(CellValue::Error("#VALUE!".to_string()));
        };
        count
    } else {
        1
    };
    let chars: Vec<char> = s.chars().collect();
    let start = chars.len().saturating_sub(n);
    let result: String = chars[start..].iter().collect();
    finished_text(ctx, result)
}

/// Largest MID start position Excel accepts (2^31).
const MID_MAX_START: usize = 2_147_483_648;
/// Largest MID length Excel accepts (2^31 - 1).
const MID_MAX_COUNT: usize = 2_147_483_647;

/// MID(text, start_num, num_chars) - extracts characters by position.
///
/// Both numbers are truncated toward zero. A start outside 1..=2^31 or a
/// length outside 0..=2^31-1 returns `#VALUE!`, as in Excel.
fn fn_mid(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("MID", args, 3, 3)?;
    let s = match eval_text_arg(&args[0], ctx)? {
        Ok(s) => s,
        Err(error) => return Ok(error),
    };
    let start = ctx.eval_number(&args[1])?;
    let count = ctx.eval_number(&args[2])?;
    let (Some(start), Some(count)) = (
        conversion::checked_trunc_count(start),
        conversion::checked_trunc_count(count),
    ) else {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    };
    if !(1..=MID_MAX_START).contains(&start) || count > MID_MAX_COUNT {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    }
    let result: String = s.chars().skip(start - 1).take(count).collect();
    finished_text(ctx, result)
}

fn fn_concatenate(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("CONCATENATE", args, 1, 255)?;
    let mut result = String::new();
    for arg in args {
        match eval_text_arg(arg, ctx)? {
            Ok(s) => {
                check_text_bytes(ctx, result.len().saturating_add(s.len()))?;
                result.push_str(&s);
            }
            Err(error) => return Ok(error),
        }
    }
    Ok(CellValue::String(result))
}

// -- Information functions --

fn fn_isnumber(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ISNUMBER", args, 1, 1)?;
    let v = ctx.eval_expr(&args[0])?;
    Ok(CellValue::Bool(matches!(
        v,
        CellValue::Number(_) | CellValue::Date(_)
    )))
}

fn fn_istext(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ISTEXT", args, 1, 1)?;
    let v = ctx.eval_expr(&args[0])?;
    Ok(CellValue::Bool(matches!(v, CellValue::String(_))))
}

fn fn_isblank(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ISBLANK", args, 1, 1)?;
    let v = ctx.eval_expr(&args[0])?;
    Ok(CellValue::Bool(matches!(v, CellValue::Empty)))
}

fn fn_iserror(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ISERROR", args, 1, 1)?;
    let v = ctx.eval_expr(&args[0])?;
    Ok(CellValue::Bool(matches!(v, CellValue::Error(_))))
}

// -- Conversion functions --

fn fn_value(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("VALUE", args, 1, 1)?;
    let v = ctx.eval_expr(&args[0])?;
    if let Some(error) = error_value(&v) {
        return Ok(error);
    }
    match ctx.number(&v) {
        Ok(n) => Ok(CellValue::Number(n)),
        Err(_) => Ok(CellValue::Error("#VALUE!".to_string())),
    }
}

/// TEXT(value, format_text) - a number in the given format, or #VALUE! when
/// that shows a date or time that the number does not have. A format given as a
/// number is its text. An empty format, also as a blank cell, gives empty text
/// for a number. Text that
/// is not a number and logical values, as TRUE or FALSE, go through the text
/// section of the format.
fn fn_text(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("TEXT", args, 2, 2)?;
    let value = ctx.eval_expr(&args[0])?;
    let format = ctx.eval_expr(&args[1])?;
    let format_code = match format {
        CellValue::String(code) => code,
        CellValue::Number(_) | CellValue::Date(_) | CellValue::Empty => coerce_to_string(&format),
        _ => return Ok(CellValue::Error("#VALUE!".to_string())),
    };
    let number = match value {
        CellValue::Bool(_) => None,
        _ => ctx.number(&value).ok(),
    };
    if let Some(number) = number {
        if format_code.is_empty() {
            return Ok(CellValue::String(String::new()));
        }
        return match crate::numfmt::format_dated(number, &format_code, ctx.date_system()) {
            Some(text) => finished_text(ctx, text),
            None => Ok(CellValue::Error("#VALUE!".to_string())),
        };
    }
    match crate::numfmt::format_text(&coerce_to_string(&value), &format_code) {
        Some(text) => finished_text(ctx, text.into_owned()),
        None => Ok(CellValue::Error("#VALUE!".to_string())),
    }
}

#[cfg(test)]
mod tests {
    use super::{
        engineering, financial, fn_sum, matches_prepared_criteria, math, text, wildcard_match,
        PreparedCriteria,
    };
    use crate::cell::CellValue;
    use crate::date_serial::DateSystem;
    use crate::formula::ast::Expr;
    use crate::formula::budget::{FormulaBudget, FormulaLimits};
    use crate::formula::eval::{evaluate, CellSnapshot, Evaluator};
    use crate::formula::parser::parse_formula;
    use crate::rich_text::RichTextRun;

    fn eval(formula: &str) -> CellValue {
        let snapshot = CellSnapshot::new("Sheet1".to_string());
        let expr = parse_formula(formula).unwrap();
        evaluate(&expr, &snapshot).unwrap()
    }

    fn matches_criteria(
        cell_value: &CellValue,
        criteria: &str,
        ctx: &Evaluator,
    ) -> crate::error::Result<bool> {
        let criteria = PreparedCriteria::new(criteria.into(), 0, DateSystem::V1900);
        matches_prepared_criteria(cell_value, &criteria, ctx)
    }

    #[test]
    fn sum_without_numbers_starts_at_positive_zero() {
        let snapshot = CellSnapshot::new("Sheet1".to_string());
        let mut evaluator = Evaluator::new(&snapshot);
        let Expr::Function { args, .. } = parse_formula("SUM(A1:A3)").unwrap() else {
            panic!("SUM should parse as a function call");
        };
        let sum = fn_sum(&args, &mut evaluator).unwrap();
        assert!(matches!(sum, CellValue::Number(n) if n == 0.0 && n.is_sign_positive()));
    }

    #[test]
    fn numeric_criteria_does_not_match_blank() {
        let snapshot = CellSnapshot::new("Sheet1".to_string());
        let evaluator = Evaluator::new(&snapshot);
        assert!(!matches_criteria(&CellValue::Empty, "0", &evaluator).unwrap());
        assert!(matches_criteria(&CellValue::Number(0.0), "0", &evaluator).unwrap());
        assert!(matches_criteria(&CellValue::Empty, "", &evaluator).unwrap());
        assert!(matches_criteria(&CellValue::Empty, "<>word", &evaluator).unwrap());
    }

    #[test]
    fn wildcard_match_preserves_excel_escaping_and_unicode_semantics() {
        let snapshot = CellSnapshot::new("Sheet1".to_string());
        let evaluator = Evaluator::new(&snapshot);

        assert!(wildcard_match("CAFÉ", "caf?", &evaluator).unwrap());
        assert!(wildcard_match("report.xlsx", "*.xlsx", &evaluator).unwrap());
        assert!(wildcard_match("*", "~*", &evaluator).unwrap());
        assert!(wildcard_match("?", "~?", &evaluator).unwrap());
        assert!(wildcard_match("~", "~~", &evaluator).unwrap());
        assert!(!wildcard_match("ab", "a?c", &evaluator).unwrap());
    }

    #[test]
    fn wildcard_match_work_is_exact_and_cumulative() {
        let snapshot = CellSnapshot::new("Sheet1".to_string());
        let limits = FormulaLimits {
            operation_match_work: 17,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let evaluator = Evaluator::with_budget(&snapshot, budget);
        assert!(wildcard_match("abc", "a*", &evaluator).unwrap());

        let limits = FormulaLimits {
            operation_match_work: 16,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let evaluator = Evaluator::with_budget(&snapshot, budget);
        let error = wildcard_match("abc", "a*", &evaluator).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.dimension_code(), "match_work");
        assert_eq!((metadata.limit(), metadata.observed()), (16, 17));

        let limits = FormulaLimits {
            operation_match_work: 33,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let evaluator = Evaluator::with_budget(&snapshot, budget);
        assert!(wildcard_match("abc", "a*", &evaluator).unwrap());
        let error = wildcard_match("abc", "a*", &evaluator).unwrap_err();
        assert_eq!(error.resource_metadata().unwrap().observed(), 34);
    }

    #[test]
    fn criteria_families_share_one_match_budget() {
        let mut snapshot = CellSnapshot::new("Sheet1".to_string());
        snapshot.set_cell("Sheet1", 1, 1, CellValue::String("CAFÉ".to_string()));
        snapshot.set_cell("Sheet1", 2, 1, CellValue::Number(2.0));
        let expression = parse_formula(
            "SUM(SUMIF(A1,\"caf?\",B1),SUMIFS(B1,A1,\"caf?\"),AVERAGEIF(A1,\"caf?\",B1),AVERAGEIFS(B1,A1,\"caf?\"),COUNTIFS(A1,\"caf?\"))",
        )
        .unwrap();

        let exact = FormulaLimits {
            operation_match_work: 170,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(exact).unwrap();
        let mut evaluator = Evaluator::with_budget(&snapshot, budget);
        assert_eq!(
            evaluator.eval_expr(&expression).unwrap(),
            CellValue::Number(9.0)
        );

        let over = FormulaLimits {
            operation_match_work: 169,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(over).unwrap();
        let mut evaluator = Evaluator::with_budget(&snapshot, budget);
        let error = evaluator.eval_expr(&expression).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.dimension_code(), "match_work");
        assert_eq!((metadata.limit(), metadata.observed()), (169, 170));
    }

    #[test]
    fn rich_text_criterion_is_precharged_and_flattened_once() {
        let mut snapshot = CellSnapshot::new("Sheet1".to_string());
        for row in 1..=3 {
            snapshot.set_cell("Sheet1", 1, row, CellValue::String("abc".to_string()));
            snapshot.set_cell("Sheet1", 3, row, CellValue::Number(f64::from(row)));
        }
        snapshot.set_cell(
            "Sheet1",
            2,
            1,
            CellValue::RichString(vec![
                RichTextRun {
                    text: "*".to_string(),
                    font: None,
                    size: None,
                    bold: false,
                    italic: false,
                    color: None,
                },
                RichTextRun {
                    text: "a*".to_string(),
                    font: None,
                    size: None,
                    bold: false,
                    italic: false,
                    color: None,
                },
            ]),
        );
        let expression = parse_formula("SUMIF(A1:A3,B1,C1:C3)").unwrap();

        let exact = FormulaLimits {
            operation_match_work: 60,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(exact).unwrap();
        let mut evaluator = Evaluator::with_budget(&snapshot, budget);
        assert_eq!(
            evaluator.eval_expr(&expression).unwrap(),
            CellValue::Number(6.0)
        );

        let over = FormulaLimits {
            operation_match_work: 59,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(over).unwrap();
        let mut evaluator = Evaluator::with_budget(&snapshot, budget);
        let error = evaluator.eval_expr(&expression).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.dimension_code(), "match_work");
        assert_eq!((metadata.limit(), metadata.observed()), (59, 60));
    }

    fn assert_evaluation_work_boundary(
        function: super::FunctionFn,
        args: &[Expr],
        exact_work: u64,
    ) {
        let snapshot = CellSnapshot::new("Sheet1".to_string());
        let limits = FormulaLimits {
            operation_evaluation_steps: exact_work,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let mut evaluator = Evaluator::with_budget(&snapshot, budget);
        function(args, &mut evaluator).unwrap();

        let limits = FormulaLimits {
            operation_evaluation_steps: exact_work - 1,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let mut evaluator = Evaluator::with_budget(&snapshot, budget);
        let error = function(args, &mut evaluator).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.dimension_code(), "operation_count");
        assert_eq!(
            (metadata.limit(), metadata.observed()),
            (exact_work - 1, exact_work)
        );
    }

    #[test]
    fn iterative_low_formula_functions_charge_exact_work() {
        assert_evaluation_work_boundary(math::fn_fact, &[Expr::Number(5.0)], 5);
        assert_evaluation_work_boundary(
            financial::fn_db,
            &[
                Expr::Number(1_000.0),
                Expr::Number(100.0),
                Expr::Number(4.0),
                Expr::Number(4.0),
            ],
            6,
        );
        assert_evaluation_work_boundary(
            financial::fn_ddb,
            &[
                Expr::Number(1_000.0),
                Expr::Number(100.0),
                Expr::Number(4.0),
                Expr::Number(3.0),
            ],
            7,
        );
        assert_evaluation_work_boundary(
            financial::fn_cumipmt,
            &[
                Expr::Number(0.01),
                Expr::Number(3.0),
                Expr::Number(1_000.0),
                Expr::Number(1.0),
                Expr::Number(3.0),
                Expr::Number(0.0),
            ],
            9,
        );
        for function in [engineering::fn_besselk, engineering::fn_bessely] {
            assert_evaluation_work_boundary(function, &[Expr::Number(16.0), Expr::Number(3.0)], 4);
        }
    }

    #[test]
    fn iterative_formula_work_cannot_reset_between_calls() {
        let snapshot = CellSnapshot::new("Sheet1".to_string());
        let limits = FormulaLimits {
            operation_evaluation_steps: 9,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let mut evaluator = Evaluator::with_budget(&snapshot, budget);
        let args = [Expr::Number(5.0)];
        math::fn_fact(&args, &mut evaluator).unwrap();
        let error = math::fn_fact(&args, &mut evaluator).unwrap_err();
        assert_eq!(error.resource_metadata().unwrap().observed(), 10);
    }

    #[test]
    fn iterative_formula_inputs_use_checked_conversions() {
        let snapshot = CellSnapshot::new("Sheet1".to_string());
        for function in [engineering::fn_besselk, engineering::fn_bessely] {
            let mut evaluator = Evaluator::new(&snapshot);
            assert_eq!(
                function(&[Expr::Number(16.0), Expr::Number(1e100)], &mut evaluator,).unwrap(),
                CellValue::Error("#NUM!".to_string())
            );
        }
        let mut evaluator = Evaluator::new(&snapshot);
        assert_eq!(
            financial::fn_cumipmt(
                &[
                    Expr::Number(0.01),
                    Expr::Number(3.0),
                    Expr::Number(1_000.0),
                    Expr::Number(1.0),
                    Expr::Number(1e100),
                    Expr::Number(0.0),
                ],
                &mut evaluator,
            )
            .unwrap(),
            CellValue::Error("#NUM!".to_string())
        );

        let mut evaluator = Evaluator::new(&snapshot);
        assert_eq!(
            math::fn_fact(&[Expr::Number(1e100)], &mut evaluator).unwrap(),
            CellValue::Error("#NUM!".to_string())
        );

        for (function, args) in [
            (
                financial::fn_db as super::FunctionFn,
                vec![
                    Expr::Number(1_000.0),
                    Expr::Number(100.0),
                    Expr::Number(f64::from(i32::MAX - 1)),
                    Expr::Number(f64::from(i32::MAX - 1)),
                ],
            ),
            (
                financial::fn_ddb as super::FunctionFn,
                vec![
                    Expr::Number(1_000.0),
                    Expr::Number(100.0),
                    Expr::Number(f64::from(i32::MAX)),
                    Expr::Number(f64::from(i32::MAX)),
                ],
            ),
        ] {
            let mut evaluator = Evaluator::new(&snapshot);
            let error = function(&args, &mut evaluator).unwrap_err();
            assert_eq!(
                error.resource_metadata().unwrap().dimension_code(),
                "operation_count"
            );
        }
    }

    /// Criteria matching without preparation: text compares by copies whose
    /// characters are folded one by one.
    fn reference_text_criteria(cell_value: &CellValue, criteria: &str) -> bool {
        use crate::formula::eval::coerce_to_number;
        let blank = matches!(cell_value, CellValue::Empty);
        if criteria.is_empty() {
            return blank || super::is_empty_text(cell_value);
        }
        let (op, val_str) = if let Some(rest) = criteria.strip_prefix("<=") {
            ("<=", rest)
        } else if let Some(rest) = criteria.strip_prefix(">=") {
            (">=", rest)
        } else if let Some(rest) = criteria.strip_prefix("<>") {
            ("<>", rest)
        } else if let Some(rest) = criteria.strip_prefix('<') {
            ("<", rest)
        } else if let Some(rest) = criteria.strip_prefix('>') {
            (">", rest)
        } else if let Some(rest) = criteria.strip_prefix('=') {
            ("=", rest)
        } else {
            ("=", criteria)
        };
        if val_str.is_empty() {
            return match op {
                "=" => blank,
                "<>" => !blank,
                _ => false,
            };
        }
        if blank {
            return op == "<>";
        }
        if let CellValue::Error(code) = cell_value {
            return match op {
                "=" => code == val_str,
                "<>" => code != val_str,
                _ => false,
            };
        }
        let cell_num = coerce_to_number(cell_value).ok();
        let crit_num: Option<f64> = val_str.parse().ok();
        if crit_num.is_some() && matches!(cell_value, CellValue::Bool(_)) {
            return op == "<>";
        }
        if !matches!(op, "=" | "<>") {
            let truth = val_str.parse::<bool>().ok();
            let same_type = match cell_value {
                CellValue::Bool(_) => truth.is_some(),
                CellValue::String(_) => truth.is_none() && crit_num.is_none(),
                _ => crit_num.is_some(),
            };
            if !same_type {
                return false;
            }
        }
        if let (Some(cn), Some(crn)) = (cell_num, crit_num) {
            return match op {
                "<=" => cn <= crn,
                ">=" => cn >= crn,
                "<>" => cn != crn,
                "<" => cn < crn,
                ">" => cn > crn,
                _ => cn == crn,
            };
        }
        // The cells and criteria of the test need no folding beyond the
        // lowercase mapping, the final sigma, the unfolded dotted I, and the
        // sharp s.
        let fold = |text: &str| -> String {
            text.chars()
                .map(|c| match c {
                    '\u{3c2}' => '\u{3c3}',
                    '\u{130}' => c,
                    c => c.to_lowercase().next().unwrap_or(c),
                })
                .collect::<String>()
                .replace('\u{df}', "ss")
        };
        let cell_lower = fold(&super::cell_value_as_text(cell_value));
        let crit_lower = fold(val_str);
        match op {
            "=" => cell_lower == crit_lower,
            "<>" => cell_lower != crit_lower,
            "<" => cell_lower < crit_lower,
            ">" => cell_lower > crit_lower,
            "<=" => cell_lower <= crit_lower,
            _ => cell_lower >= crit_lower,
        }
    }

    #[test]
    fn prepared_text_criteria_keep_unicode_case_semantics() {
        let snapshot = CellSnapshot::new("Sheet1".to_string());
        let evaluator = Evaluator::new(&snapshot);
        let text = |value: &str| CellValue::String(value.to_string());
        let cells = [
            CellValue::Empty,
            CellValue::Number(5.0),
            CellValue::Number(0.0),
            CellValue::Bool(true),
            CellValue::Error("#N/A".to_string()),
            text(""),
            text("5"),
            text("abc"),
            text("ABC"),
            text("abd"),
            text("b"),
            text("Caf\u{e9}"),
            text("CAF\u{c9}"),
            text("\u{39f}\u{394}\u{39f}\u{3a3}"),
            text("\u{3bf}\u{3b4}\u{3bf}\u{3c2}"),
            text("\u{3bf}\u{3b4}\u{3bf}\u{3c3}"),
            text("\u{212a}"),
            text("k"),
            text("\u{130}"),
            text("i\u{307}"),
            text("stra\u{df}e"),
            text("\u{d55c}\u{ae00}"),
        ];
        let criteria = [
            "",
            "=",
            "<>",
            ">",
            "5",
            ">4",
            "<=5",
            "<>5",
            "abc",
            "=ABC",
            "<>abc",
            "<abd",
            ">ab",
            ">=caf\u{e9}",
            "<=CAF\u{c9}",
            "\u{39f}\u{394}\u{39f}\u{3a3}",
            "=\u{3bf}\u{3b4}\u{3bf}\u{3c2}",
            "\u{3bf}\u{3b4}\u{3bf}\u{3c3}",
            "K",
            "\u{212a}",
            "<>\u{130}",
            "i\u{307}",
            ">B",
            "<b",
            "<true",
            ">=true",
            ">false",
            "TRUE",
            "#N/A",
            "STRASSE",
            ">\u{d55c}",
        ];
        for criterion in criteria {
            for cell in &cells {
                assert_eq!(
                    matches_criteria(cell, criterion, &evaluator).unwrap(),
                    reference_text_criteria(cell, criterion),
                    "{cell:?} against {criterion:?}"
                );
            }
        }
    }

    #[test]
    fn long_criteria_and_lookup_values_are_not_reprocessed_per_cell() {
        const CELLS: u32 = 4_096;
        let mut snapshot = CellSnapshot::new("Sheet1".to_string());
        for row in 1..=CELLS {
            snapshot.set_cell("Sheet1", 1, row, CellValue::String("x".to_string()));
        }
        let long = "a".repeat(4 * 1024 * 1024);
        snapshot.set_cell("Sheet1", 2, 1, CellValue::String(long.clone()));
        snapshot.set_cell("Sheet1", 2, 2, CellValue::String(format!(">{long}")));
        snapshot.set_cell(
            "Sheet1",
            2,
            3,
            CellValue::String("\u{c9}".repeat(2 * 1024 * 1024)),
        );
        drop(long);

        let started = std::time::Instant::now();
        for (formula, expected) in [
            ("COUNTIF(A1:A4096,B1)", CellValue::Number(0.0)),
            ("COUNTIF(A1:A4096,B2)", CellValue::Number(f64::from(CELLS))),
            ("COUNTIF(A1:A4096,B3)", CellValue::Number(0.0)),
            ("SUMIF(A1:A4096,B1)", CellValue::Number(0.0)),
            ("MATCH(B1,A1:A4096,0)", CellValue::Error("#N/A".to_string())),
            (
                "VLOOKUP(B1,A1:A4096,1,FALSE)",
                CellValue::Error("#N/A".to_string()),
            ),
        ] {
            let expr = parse_formula(formula).unwrap();
            assert_eq!(evaluate(&expr, &snapshot).unwrap(), expected, "{formula}");
        }
        // Reprocessing the 4 MiB operand for each of the 4,096 cells takes
        // minutes; preparing it once takes milliseconds.
        let elapsed = started.elapsed();
        assert!(
            elapsed < std::time::Duration::from_secs(20),
            "took {elapsed:?}"
        );
    }

    /// Evaluate `formula` with `operation_evaluation_steps` set to `limit`.
    fn eval_with_step_limit(
        snapshot: &CellSnapshot,
        formula: &str,
        limit: u64,
    ) -> crate::error::Result<CellValue> {
        let limits = FormulaLimits {
            operation_evaluation_steps: limit,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let mut evaluator = Evaluator::with_budget(snapshot, budget);
        evaluator.eval_expr(&parse_formula(formula).unwrap())
    }

    #[test]
    fn iterative_financial_solvers_charge_each_iteration() {
        let mut snapshot = CellSnapshot::new("Sheet1".to_string());
        for (row, (value, date)) in [(-100.0, 45_000.0), (60.0, 45_365.0), (60.0, 45_730.0)]
            .into_iter()
            .enumerate()
        {
            let row = u32::try_from(row).unwrap() + 1;
            snapshot.set_cell("Sheet1", 1, row, CellValue::Number(value));
            snapshot.set_cell("Sheet1", 2, row, CellValue::Number(date));
        }

        // One step for the function node, then one pass over the three
        // values (IRR, XIRR) or one step (RATE, whose three arguments cost
        // three more steps) per Newton iteration.
        for (formula, limit, observed) in [
            ("IRR(A1:A3)", 6, 7),
            ("XIRR(A1:A3,B1:B3)", 6, 7),
            ("RATE(3,-100,250)", 5, 6),
        ] {
            let error = eval_with_step_limit(&snapshot, formula, limit).unwrap_err();
            let metadata = error.resource_metadata().unwrap();
            assert_eq!(metadata.dimension_code(), "operation_count", "{formula}");
            assert_eq!(
                (metadata.limit(), metadata.observed()),
                (limit, observed),
                "{formula}"
            );

            let CellValue::Number(solved) =
                eval_with_step_limit(&snapshot, formula, 1_000).unwrap()
            else {
                panic!("{formula} did not converge");
            };
            assert!(solved > 0.09 && solved < 0.14, "{formula} = {solved}");
        }
    }

    #[test]
    fn countif_and_search_share_exact_match_work() {
        let mut snapshot = CellSnapshot::new("Sheet1".to_string());
        snapshot.set_cell("Sheet1", 1, 1, CellValue::String("abc".to_string()));
        let countif = parse_formula("COUNTIF(A1,\"a*\")").unwrap();
        let limits = FormulaLimits {
            operation_match_work: 17,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let mut evaluator = Evaluator::with_budget(&snapshot, budget);
        assert_eq!(
            evaluator.eval_expr(&countif).unwrap(),
            CellValue::Number(1.0)
        );

        let limits = FormulaLimits {
            operation_match_work: 16,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let mut evaluator = Evaluator::with_budget(&snapshot, budget);
        let error = evaluator.eval_expr(&countif).unwrap_err();
        assert_eq!(error.resource_metadata().unwrap().observed(), 17);

        let args = [
            Expr::String("a*c".to_string()),
            Expr::String("abc".to_string()),
        ];
        let limits = FormulaLimits {
            operation_match_work: 22,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let mut evaluator = Evaluator::with_budget(&snapshot, budget);
        assert_eq!(
            text::fn_search(&args, &mut evaluator).unwrap(),
            CellValue::Number(1.0)
        );

        let limits = FormulaLimits {
            operation_match_work: 21,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let mut evaluator = Evaluator::with_budget(&snapshot, budget);
        let error = text::fn_search(&args, &mut evaluator).unwrap_err();
        assert_eq!(error.resource_metadata().unwrap().observed(), 22);
    }

    #[test]
    fn search_preserves_excel_escaping_unicode_and_cumulative_work() {
        assert_eq!(eval(r#"SEARCH("~*","a*b")"#), CellValue::Number(2.0));
        assert_eq!(eval(r#"SEARCH("~?","a?b")"#), CellValue::Number(2.0));
        assert_eq!(eval(r#"SEARCH("~~","a~b")"#), CellValue::Number(2.0));
        assert_eq!(eval(r#"SEARCH("caf?","xxCAFÉ")"#), CellValue::Number(3.0));

        let snapshot = CellSnapshot::new("Sheet1".to_string());
        let limits = FormulaLimits {
            operation_match_work: 43,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let mut evaluator = Evaluator::with_budget(&snapshot, budget);
        let args = [
            Expr::String("a*c".to_string()),
            Expr::String("abc".to_string()),
        ];
        text::fn_search(&args, &mut evaluator).unwrap();
        let error = text::fn_search(&args, &mut evaluator).unwrap_err();
        assert_eq!(error.resource_metadata().unwrap().observed(), 44);
    }

    #[test]
    fn search_rejects_large_failure_before_state_allocation() {
        let snapshot = CellSnapshot::new("Sheet1".to_string());
        let args = [
            Expr::String(format!("{}z", "*a".repeat(512))),
            Expr::String("a".repeat(1_024)),
        ];
        let limits = FormulaLimits {
            operation_match_work: 1_048_576,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let mut evaluator = Evaluator::with_budget(&snapshot, budget);
        let error = text::fn_search(&args, &mut evaluator).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.dimension_code(), "match_work");
        assert!(metadata.observed() > metadata.limit());
    }

    #[test]
    fn substitute_and_width_outputs_are_precharged_exactly() {
        let snapshot = CellSnapshot::new("Sheet1".to_string());
        let substitute = Expr::Function {
            name: "SUBSTITUTE".to_string(),
            args: vec![
                Expr::String("aaaa".to_string()),
                Expr::String("a".to_string()),
                Expr::String("bb".to_string()),
            ],
        };
        let limits = FormulaLimits {
            operation_output_bytes: 15,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let mut evaluator = Evaluator::with_budget(&snapshot, budget);
        assert_eq!(
            evaluator.eval_expr(&substitute).unwrap(),
            CellValue::String("bbbbbbbb".to_string())
        );

        let limits = FormulaLimits {
            operation_output_bytes: 14,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let mut evaluator = Evaluator::with_budget(&snapshot, budget);
        let error = evaluator.eval_expr(&substitute).unwrap_err();
        assert_eq!(error.resource_metadata().unwrap().observed(), 15);

        for (function_name, args, exact) in [
            ("DEC2HEX", vec![Expr::Number(1.0), Expr::Number(10.0)], 10),
            (
                "HEX2BIN",
                vec![Expr::String("1".to_string()), Expr::Number(10.0)],
                11,
            ),
            (
                "HEX2OCT",
                vec![Expr::String("1".to_string()), Expr::Number(10.0)],
                11,
            ),
        ] {
            let expression = Expr::Function {
                name: function_name.to_string(),
                args,
            };
            let limits = FormulaLimits {
                operation_output_bytes: exact,
                ..FormulaLimits::secure_default()
            };
            let budget = FormulaBudget::for_calculation(limits).unwrap();
            let mut evaluator = Evaluator::with_budget(&snapshot, budget);
            evaluator.eval_expr(&expression).unwrap();

            let limits = FormulaLimits {
                operation_output_bytes: exact - 1,
                ..FormulaLimits::secure_default()
            };
            let budget = FormulaBudget::for_calculation(limits).unwrap();
            let mut evaluator = Evaluator::with_budget(&snapshot, budget);
            let error = evaluator.eval_expr(&expression).unwrap_err();
            assert_eq!(error.resource_metadata().unwrap().observed(), exact);
        }
    }

    #[test]
    fn substitute_rejects_large_amplification_before_allocation() {
        let snapshot = CellSnapshot::new("Sheet1".to_string());
        let args = [
            Expr::String("a".repeat(32_767)),
            Expr::String("a".to_string()),
            Expr::String("b".repeat(32_767)),
        ];
        let mut evaluator = Evaluator::new(&snapshot);
        let error = text::fn_substitute(&args, &mut evaluator).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.dimension_code(), "output_bytes");
        assert!(metadata.observed() > metadata.limit());
    }

    #[test]
    fn substitute_output_budget_is_cumulative() {
        let snapshot = CellSnapshot::new("Sheet1".to_string());
        let limits = FormulaLimits {
            operation_output_bytes: 29,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let mut evaluator = Evaluator::with_budget(&snapshot, budget);
        let expression = Expr::Function {
            name: "SUBSTITUTE".to_string(),
            args: vec![
                Expr::String("aaaa".to_string()),
                Expr::String("a".to_string()),
                Expr::String("bb".to_string()),
            ],
        };
        evaluator.eval_expr(&expression).unwrap();
        let error = evaluator.eval_expr(&expression).unwrap_err();
        assert_eq!(error.resource_metadata().unwrap().observed(), 30);
    }

    #[test]
    fn cumprinc_charges_checked_period_work_before_iteration() {
        let snapshot = CellSnapshot::new("Sheet1".to_string());
        let args = [
            Expr::Number(0.01),
            Expr::Number(3.0),
            Expr::Number(1_000.0),
            Expr::Number(1.0),
            Expr::Number(3.0),
            Expr::Number(0.0),
        ];
        let exact = FormulaLimits {
            operation_evaluation_steps: 9,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(exact).unwrap();
        let mut evaluator = Evaluator::with_budget(&snapshot, budget);
        assert!(matches!(
            financial::fn_cumprinc(&args, &mut evaluator).unwrap(),
            CellValue::Number(_)
        ));

        let over = FormulaLimits {
            operation_evaluation_steps: 8,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(over).unwrap();
        let mut evaluator = Evaluator::with_budget(&snapshot, budget);
        let error = financial::fn_cumprinc(&args, &mut evaluator).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.dimension_code(), "operation_count");
        assert_eq!((metadata.limit(), metadata.observed()), (8, 9));
    }

    #[test]
    fn cumprinc_rejects_unrepresentable_periods_without_iteration() {
        let snapshot = CellSnapshot::new("Sheet1".to_string());
        let args = [
            Expr::Number(0.01),
            Expr::Number(3.0),
            Expr::Number(1_000.0),
            Expr::Number(1.0),
            Expr::Number(1e100),
            Expr::Number(0.0),
        ];
        let limits = FormulaLimits {
            operation_evaluation_steps: 6,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let mut evaluator = Evaluator::with_budget(&snapshot, budget);
        assert_eq!(
            financial::fn_cumprinc(&args, &mut evaluator).unwrap(),
            CellValue::Error("#NUM!".to_string())
        );
    }

    #[test]
    fn cumprinc_rejects_non_finite_intermediate_results() {
        let snapshot = CellSnapshot::new("Sheet1".to_string());
        let args = [
            Expr::Number(f64::MAX),
            Expr::Number(1.0),
            Expr::Number(f64::MAX),
            Expr::Number(1.0),
            Expr::Number(1.0),
            Expr::Number(0.0),
        ];
        let mut evaluator = Evaluator::new(&snapshot);
        assert_eq!(
            financial::fn_cumprinc(&args, &mut evaluator).unwrap(),
            CellValue::Error("#NUM!".to_string())
        );
    }

    #[test]
    fn power_rejects_non_finite_results() {
        assert_eq!(eval("POWER(-1,0.5)"), CellValue::Error("#NUM!".to_string()));
        assert_eq!(
            eval("POWER(1E308,2)"),
            CellValue::Error("#NUM!".to_string())
        );
    }

    #[test]
    fn len_counts_unicode_scalars() {
        assert_eq!(eval("LEN(\"café\")"), CellValue::Number(4.0));
        assert_eq!(eval("LEN(\"한글🚀\")"), CellValue::Number(3.0));
    }

    #[test]
    fn text_applies_excel_number_formats() {
        assert_eq!(
            eval("TEXT(12.345,\"0.00\")"),
            CellValue::String("12.35".to_string())
        );
        assert_eq!(
            eval("TEXT(1234.5,\"#,##0.00\")"),
            CellValue::String("1,234.50".to_string())
        );
        assert_eq!(
            eval("TEXT(0.256,\"0.0%\")"),
            CellValue::String("25.6%".to_string())
        );
        assert_eq!(
            eval("TEXT(45292,\"m/d/yyyy\")"),
            CellValue::String("1/1/2024".to_string())
        );
        assert_eq!(
            eval("TEXT(0.625,\"h:mm AM/PM\")"),
            CellValue::String("3:00 PM".to_string())
        );
    }

    #[test]
    fn text_requires_text_or_number_format_and_returns_text_unchanged() {
        assert_eq!(eval("TEXT(12,0)"), CellValue::String("12".to_string()));
        assert_eq!(
            eval("TEXT(12,TRUE)"),
            CellValue::Error("#VALUE!".to_string())
        );
        assert_eq!(
            eval("TEXT(\"word\",\"0.00\")"),
            CellValue::String("word".to_string())
        );
    }

    #[test]
    fn wildcard_cost_split_charges_as_before() {
        use crate::formula::budget::{FormulaBudget, FormulaLimits};

        let mut state = 0x2545_f491_4f6c_dd1d_u64;
        let mut next = move || {
            state ^= state << 13;
            state ^= state >> 7;
            state ^= state << 17;
            state
        };
        let alphabet = ['a', 'B', '*', '?', '~', '\u{e9}', '\u{d55c}', 'x'];
        let word = |next: &mut dyn FnMut() -> u64| -> String {
            (0..next() % 9)
                .map(|_| alphabet[(next() % alphabet.len() as u64) as usize])
                .collect()
        };
        let describe = |result: &crate::error::Result<bool>| match result {
            Ok(matched) => format!("{matched}"),
            Err(error) => format!("{error}"),
        };
        let snapshot = crate::formula::eval::CellSnapshot::new("Sheet1".to_string());
        for case in 0..10_000 {
            let text = word(&mut next);
            let pattern = word(&mut next);
            let prepaid = next() % 12;
            let limit = match next() % 3 {
                0 => FormulaLimits::secure_default().operation_match_work,
                _ => next() % 40,
            };
            let start = next() % 30;
            let limits = FormulaLimits {
                operation_match_work: limit,
                ..FormulaLimits::secure_default()
            };
            let before = FormulaBudget::for_calculation(limits).unwrap();
            let after = FormulaBudget::for_calculation(limits).unwrap();
            let _ = before.charge_match_work(start);
            let _ = after.charge_match_work(start);
            let expected = super::dense_reference::wildcard_match_with_prepaid(
                &text,
                &pattern,
                prepaid,
                &Evaluator::with_budget(&snapshot, before.clone()),
            );
            let actual = super::wildcard_match_with_prepaid(
                &text,
                &pattern,
                prepaid,
                &Evaluator::with_budget(&snapshot, after.clone()),
            );
            assert_eq!(
                (describe(&actual), after.match_work_charged()),
                (describe(&expected), before.match_work_charged()),
                "case {case}: {text:?} {pattern:?} prepaid {prepaid} limit {limit}"
            );
        }
    }
}
