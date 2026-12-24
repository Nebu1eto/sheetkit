//! The table of built-in functions: what computes each one and how each of its
//! parameters takes its argument.

use crate::cell::CellValue;
use crate::error::{Error, Result};
use crate::formula::ast::Expr;
use crate::formula::eval::{ErrorArguments, Evaluator, ScalarRange};
use crate::formula::functions::{
    aggregate, database, date_ext, date_time, dynamic_array, engineering, engineering_ext,
    financial, financial_ext, information, lambda, logical, lookup, math, math_trig, matrix,
    reference, reference_info, stat_basic, stat_dist, stat_regression, statistical, text, text_ext,
    FunctionFn, RangeParameter,
};
use crate::formula::value::{Mode, Value as FormulaValue};

/// How a parameter takes its argument.
///
/// In an array formula every range is an array where a value is expected. In
/// an ordinary formula it gives one cell there (implicit intersection), except
/// in the argument of a parameter that takes arrays. An array spreads in both.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Parameter {
    /// One value. An array calls the function once for each element.
    Value,
    /// One value, of a reference the one in its first cell.
    FirstCell,
    /// One value; of an array the first one. An array formula that fills several
    /// cells spreads it, and so does `N(IF(..))`. Ends the effect of a parameter
    /// around the function that takes arrays.
    Element,
    /// Like [`Element`](Self::Element), but an array spreads in an array formula
    /// and in the argument of a parameter that takes arrays.
    Selector,
    /// One value of an Analysis ToolPak function. A reference to several cells
    /// is #VALUE!, but not the array of an expression over them.
    NoReference,
    /// Every value of a reference or an array.
    Cells,
    /// A reference or an array that the function searches.
    Table,
    /// Like [`Cells`](Self::Cells), but the argument is calculated as an array
    /// also in an ordinary formula.
    Array,
    /// Like [`Table`](Self::Table), but the argument is calculated as an array
    /// also in an ordinary formula.
    ArrayTable,
    /// A reference and nothing else.
    Reference,
    /// A reference of which only the position counts.
    Position,
    /// A value, an array, or a reference as it is.
    Whole,
    /// A value or a reference that the function may return as it is. Ends the
    /// effect of a parameter around the function that takes arrays.
    Passes,
    /// One value. Ends the effect of a parameter around the function that takes
    /// arrays.
    Stops,
}

impl Parameter {
    /// The mode in which the argument is calculated in a call in `mode`.
    pub(crate) fn mode(self, mode: Mode) -> Mode {
        match self {
            Self::Element | Self::Selector => mode.of_element(),
            Self::Passes => mode.of_branch(),
            Self::Stops => mode.of_condition(),
            Self::Array | Self::ArrayTable => mode.of_array(),
            Self::Cells | Self::Table | Self::Whole => mode.of_several(),
            Self::Value
            | Self::FirstCell
            | Self::NoReference
            | Self::Reference
            | Self::Position => mode.of_operand(),
        }
    }

    /// Whether an array or a reference is handed over as a whole.
    pub(crate) fn takes_whole(self) -> bool {
        self.reads_range().is_some()
    }

    /// What the parameter does with a whole range, or `None` when it takes one
    /// value.
    pub(crate) fn reads_range(self) -> Option<RangeParameter> {
        match self {
            Self::Cells | Self::Reference => Some(RangeParameter::Cells),
            Self::Table | Self::ArrayTable => Some(RangeParameter::Table),
            Self::Array => Some(RangeParameter::Array),
            Self::Position => Some(RangeParameter::Position),
            _ => None,
        }
    }
}

/// The parameters of a function: `first`, and then `rest` again and again.
#[derive(Clone, Copy)]
pub(crate) struct Parameters {
    first: &'static [Parameter],
    rest: &'static [Parameter],
}

impl Parameters {
    /// The parameter `index`; one that the function does not have takes a value.
    pub(crate) fn get(&self, index: usize) -> Parameter {
        match index.checked_sub(self.first.len()) {
            None => self.first[index],
            Some(_) if self.rest.is_empty() => Parameter::Value,
            Some(index) => self.rest[index % self.rest.len()],
        }
    }
}

/// A function that takes part in array calculation itself. It gives an array or
/// a reference, or treats one among its arguments in a way that its parameters
/// do not tell.
pub(crate) type ValueFn = fn(&[Expr], &mut Evaluator, Mode) -> Result<FormulaValue>;

/// What a function reads for a reference to several areas. In the place of one
/// value it is #VALUE!.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Unions {
    /// The values of all areas.
    Values,
    /// The reference itself.
    Areas,
    /// An error value.
    Error(&'static str),
    /// Excel's result is not known.
    Unknown,
}

/// The body of a function for array calculation.
#[derive(Clone, Copy)]
pub(crate) enum ArrayBody {
    /// The function for one value.
    Same,
    /// Called with evaluated arguments: values, [`Expr::Array`], and
    /// references.
    Evaluated(ValueFn),
    /// Called with the expressions of its arguments, which it evaluates.
    Lazy(ValueFn),
}

/// A built-in function and how the evaluator treats its arguments.
#[derive(Clone, Copy)]
pub(crate) struct Builtin {
    pub(crate) func: FunctionFn,
    pub(crate) array_body: ArrayBody,
    /// Whether the result is an array, whatever the arguments are.
    pub(crate) gives_array: bool,
    pub(crate) parameters: Parameters,
    pub(crate) unions: Unions,
    /// How a direct argument reads a range where one value is expected.
    pub(crate) ranges: ScalarRange,
    /// Whether an error among the arguments is the result.
    pub(crate) errors: ErrorArguments,
    /// Whether every call gives another result.
    pub(crate) is_random: bool,
}

/// A function with the parameters `first`, and then `rest` again and again.
/// The first error that it evaluates among its arguments is the result.
pub(super) const fn repeats(
    func: FunctionFn,
    first: &'static [Parameter],
    rest: &'static [Parameter],
) -> Builtin {
    let mut ranges = ScalarRange::Intersect;
    let mut unions = Unions::Values;
    let mut index = 0;
    while index < first.len() + rest.len() {
        let parameter = if index < first.len() {
            first[index]
        } else {
            rest[index - first.len()]
        };
        match parameter {
            Parameter::FirstCell => ranges = ScalarRange::FirstCell,
            Parameter::NoReference => ranges = ScalarRange::Reject,
            Parameter::Table | Parameter::ArrayTable => unions = Unions::Error("#N/A"),
            Parameter::Array | Parameter::Reference => unions = Unions::Error("#VALUE!"),
            Parameter::Position => unions = Unions::Error("#REF!"),
            _ => {}
        }
        index += 1;
    }
    Builtin {
        func,
        array_body: ArrayBody::Same,
        gives_array: false,
        parameters: Parameters { first, rest },
        unions,
        ranges,
        errors: ErrorArguments::Propagate,
        is_random: false,
    }
}

/// A function with these parameters; see [`repeats`].
pub(super) const fn takes(func: FunctionFn, parameters: &'static [Parameter]) -> Builtin {
    repeats(func, parameters, &[])
}

/// A function that gives an array, or that has to tell a reference from a value,
/// with the parameters `first`, and then `rest` again and again. `body` gets evaluated arguments, and every formula with a
/// call of the function is an array calculation.
pub(super) const fn gives_array(
    body: ValueFn,
    first: &'static [Parameter],
    rest: &'static [Parameter],
) -> Builtin {
    let builtin = repeats(no_single_value, first, rest).values(body);
    Builtin {
        gives_array: true,
        ..builtin
    }
}

/// Stands for a function that gives an array in the evaluation of one value at
/// a time, which takes such a formula only when SheetKit cannot calculate it.
fn no_single_value(_: &[Expr], _: &mut Evaluator) -> Result<CellValue> {
    Err(Error::FormulaError("#VALUE!".to_string()))
}

impl Builtin {
    pub(super) const fn errors(self, errors: ErrorArguments) -> Self {
        Self { errors, ..self }
    }

    pub(super) const fn random(self) -> Self {
        Self {
            is_random: true,
            ..self
        }
    }

    pub(super) const fn unions(self, unions: Unions) -> Self {
        Self { unions, ..self }
    }

    pub(super) const fn values(self, body: ValueFn) -> Self {
        Self {
            array_body: ArrayBody::Evaluated(body),
            ..self
        }
    }

    pub(super) const fn lazy(self, body: ValueFn) -> Self {
        Self {
            array_body: ArrayBody::Lazy(body),
            ..self
        }
    }
}

/// Whether the function `name` (uppercase) counts a text in a cell as 0 and a
/// logical value as 0 or 1.
pub(crate) fn counts_text(name: &str) -> bool {
    matches!(
        super::strip_function_prefix(name),
        "AVERAGEA" | "MAXA" | "MINA" | "STDEVA" | "STDEVPA" | "VARA" | "VARPA"
    )
}

/// What the function `name`, given in uppercase and without a prefix, reads in a
/// parameter that takes a whole reference for one to the same cells of several
/// sheets, such as `Jan:Mar!A1`.
pub(crate) fn sheet_spans(name: &str) -> Unions {
    match name {
        "AND" | "AVEDEV" | "AVERAGE" | "AVERAGEA" | "CONCAT" | "COUNT" | "COUNTA" | "DEVSQ"
        | "FREQUENCY" | "GEOMEAN" | "HARMEAN" | "KURT" | "LARGE" | "MAX" | "MAXA" | "MEDIAN"
        | "MIN" | "MINA" | "MIRR" | "NPV" | "OR" | "PERCENTILE" | "PERCENTILE.EXC"
        | "PERCENTILE.INC" | "PERCENTRANK" | "PRODUCT" | "QUARTILE" | "QUARTILE.EXC" | "RANK"
        | "RANK.AVG" | "RANK.EQ" | "SKEW" | "SKEW.P" | "SMALL" | "STDEV" | "STDEV.P"
        | "STDEV.S" | "STDEVA" | "STDEVP" | "STDEVPA" | "SUM" | "SUMSQ" | "TRIMMEAN" | "VAR"
        | "VAR.P" | "VAR.S" | "VARA" | "VARP" | "VARPA" | "XOR" | "ZTEST" => Unions::Values,
        "CORREL" | "COVAR" | "ISREF" | "MDETERM" | "MODE" | "MODE.SNGL" | "PROB" | "SUMPRODUCT"
        | "SUMX2MY2" | "TRANSPOSE" | "TTEST" => Unions::Error("#REF!"),
        "AREAS" | "AVERAGEIF" | "COLUMN" | "COLUMNS" | "COUNTBLANK" | "COUNTIF" | "COUNTIFS"
        | "FVSCHEDULE" | "GCD" | "GROWTH" | "HLOOKUP" | "INDEX" | "IRR" | "LCM" | "LOOKUP"
        | "MATCH" | "MAXIFS" | "MULTINOMIAL" | "N" | "NETWORKDAYS" | "OFFSET" | "ROW" | "ROWS"
        | "SUBTOTAL" | "SUMIF" | "SUMIFS" | "T" | "VLOOKUP" | "WORKDAY" | "XNPV" => {
            Unions::Error("#VALUE!")
        }
        _ => Unions::Unknown,
    }
}

/// Whether Excel calls the function `name`, given in uppercase and without a prefix,
/// once for each reference in an array of references, such as
/// `OFFSET(A1,{0;1},0)`, and gives the array of the results.
pub(crate) fn spreads_references(name: &str) -> bool {
    matches!(
        name,
        "AVERAGEIF"
            | "AVERAGEIFS"
            | "COUNTBLANK"
            | "COUNTIF"
            | "COUNTIFS"
            | "MAXIFS"
            | "MINIFS"
            | "N"
            | "SUBTOTAL"
            | "SUMIF"
            | "SUMIFS"
            | "T"
    )
}

/// The built-in function `name`, given in uppercase and without a prefix.
pub(crate) fn builtin(name: &str) -> Option<Builtin> {
    use ErrorArguments::{PropagateRanges, Receive};
    use Parameter::{
        Array, ArrayTable, Cells, Element, FirstCell, NoReference, Passes, Position, Reference,
        Selector, Stops, Table, Value, Whole,
    };

    Some(match name {
        "SUM" => repeats(super::fn_sum, &[], &[Cells]),
        "AVERAGE" => repeats(super::fn_average, &[], &[Cells]),
        "COUNT" => repeats(super::fn_count, &[], &[Cells]).errors(Receive),
        "COUNTA" => repeats(super::fn_counta, &[], &[Cells]).errors(Receive),
        "MIN" => repeats(super::fn_min, &[], &[Cells]),
        "MAX" => repeats(super::fn_max, &[], &[Cells]),
        "IF" => takes(super::fn_if, &[Stops, Passes, Passes]).lazy(logical::if_value),
        "ABS" => repeats(super::fn_abs, &[], &[Value]),
        "INT" => repeats(super::fn_int, &[], &[Value]),
        "ROUND" => repeats(super::fn_round, &[], &[Value]),
        "MOD" => repeats(super::fn_mod, &[], &[Value]),
        "POWER" => repeats(super::fn_power, &[], &[Value]),
        "SQRT" => repeats(super::fn_sqrt, &[], &[Value]),
        "LEN" => repeats(super::fn_len, &[], &[Value]),
        "LOWER" => repeats(super::fn_lower, &[], &[Value]),
        "UPPER" => repeats(super::fn_upper, &[], &[Value]),
        "TRIM" => repeats(super::fn_trim, &[], &[Value]),
        "LEFT" => repeats(super::fn_left, &[], &[Value]),
        "RIGHT" => repeats(super::fn_right, &[], &[Value]),
        "MID" => repeats(super::fn_mid, &[], &[Value]),
        "CONCATENATE" => repeats(super::fn_concatenate, &[], &[Value]),
        "AND" => repeats(super::fn_and, &[], &[Cells]).errors(PropagateRanges),
        "OR" => repeats(super::fn_or, &[], &[Cells]).errors(PropagateRanges),
        "NOT" => repeats(super::fn_not, &[], &[Value]),
        "ISNUMBER" => repeats(super::fn_isnumber, &[], &[Value]).errors(Receive),
        "ISTEXT" => repeats(super::fn_istext, &[], &[Value]).errors(Receive),
        "ISBLANK" => repeats(super::fn_isblank, &[], &[Value]).errors(Receive),
        "ISERROR" => repeats(super::fn_iserror, &[], &[Value]).errors(Receive),
        "VALUE" => repeats(super::fn_value, &[], &[Value]),
        "TEXT" => repeats(super::fn_text, &[], &[Value]),
        "SUMIF" => takes(math::fn_sumif, &[Reference, Value, Reference]).errors(Receive),
        "SUMIFS" => repeats(math::fn_sumifs, &[Reference], &[Reference, Value])
            .errors(Receive)
            .unions(Unions::Unknown),
        "ROUNDUP" => repeats(math::fn_roundup, &[], &[Value]),
        "ROUNDDOWN" => repeats(math::fn_rounddown, &[], &[Value]),
        "CEILING" => repeats(math::fn_ceiling, &[], &[Value]),
        "FLOOR" => repeats(math::fn_floor, &[], &[Value]),
        "SIGN" => repeats(math::fn_sign, &[], &[Value]),
        "RAND" => repeats(math::fn_rand, &[], &[Value]),
        "RANDBETWEEN" => repeats(math::fn_randbetween, &[], &[NoReference]).random(),
        "PI" => repeats(math::fn_pi, &[], &[Value]),
        "LOG" => repeats(math::fn_log, &[], &[Value]),
        "LOG10" => repeats(math::fn_log10, &[], &[Value]),
        "LN" => repeats(math::fn_ln, &[], &[Value]),
        "EXP" => repeats(math::fn_exp, &[], &[Value]),
        "PRODUCT" => repeats(math::fn_product, &[], &[Cells]),
        "SUMPRODUCT" => repeats(math::fn_sumproduct, &[], &[Array]),
        "QUOTIENT" => repeats(math::fn_quotient, &[], &[NoReference]),
        "FACT" => repeats(math::fn_fact, &[], &[Value]),
        "AVERAGEIF" => takes(statistical::fn_averageif, &[Reference, Value, Reference])
            .errors(Receive)
            .unions(Unions::Unknown),
        "AVERAGEIFS" => repeats(
            statistical::fn_averageifs,
            &[Reference],
            &[Reference, Value],
        )
        .errors(Receive)
        .unions(Unions::Unknown),
        "COUNTBLANK" => takes(statistical::fn_countblank, &[Reference]).errors(Receive),
        "COUNTIF" => takes(statistical::fn_countif, &[Reference, Value]).errors(Receive),
        "COUNTIFS" => repeats(statistical::fn_countifs, &[], &[Reference, Value])
            .errors(Receive)
            .unions(Unions::Unknown),
        "MEDIAN" => repeats(statistical::fn_median, &[], &[Cells]),
        "LARGE" => takes(statistical::fn_large, &[Cells, Value]).errors(PropagateRanges),
        "SMALL" => takes(statistical::fn_small, &[Cells, Value]).errors(PropagateRanges),
        "ISERR" => repeats(information::fn_iserr, &[], &[Value]).errors(Receive),
        "ISNA" => repeats(information::fn_isna, &[], &[Value]).errors(Receive),
        "ISLOGICAL" => repeats(information::fn_islogical, &[], &[Value]).errors(Receive),
        "ISEVEN" => repeats(information::fn_iseven, &[], &[NoReference]),
        "ISODD" => repeats(information::fn_isodd, &[], &[NoReference]),
        "TYPE" => takes(information::fn_type, &[Whole])
            .values(information::type_value)
            .errors(Receive),
        "N" => takes(information::fn_n, &[FirstCell]),
        "NA" => repeats(information::fn_na, &[], &[Value]),
        "ERROR.TYPE" => repeats(information::fn_error_type, &[], &[Value]).errors(Receive),
        "CONCAT" => repeats(text::fn_concat, &[], &[Cells]).unions(Unions::Error("#VALUE!")),
        "FIND" => repeats(text::fn_find, &[], &[Value]),
        "SEARCH" => repeats(text::fn_search, &[], &[Value]),
        "SUBSTITUTE" => repeats(text::fn_substitute, &[], &[Value]),
        "REPLACE" => repeats(text::fn_replace, &[], &[Value]),
        "REPT" => repeats(text::fn_rept, &[], &[Value]),
        "EXACT" => repeats(text::fn_exact, &[], &[Value]),
        "T" => takes(text::fn_t, &[FirstCell]),
        "PROPER" => repeats(text::fn_proper, &[], &[Value]),
        "TRUE" => repeats(logical::fn_true, &[], &[Value]),
        "FALSE" => repeats(logical::fn_false, &[], &[Value]),
        "IFERROR" => takes(logical::fn_iferror, &[Stops, Stops])
            .lazy(logical::iferror_value)
            .errors(Receive),
        "IFNA" => takes(logical::fn_ifna, &[Stops, Stops])
            .lazy(logical::ifna_value)
            .errors(Receive),
        "IFS" => repeats(logical::fn_ifs, &[], &[Stops, Passes]).lazy(logical::ifs_value),
        "SWITCH" => repeats(logical::fn_switch, &[Stops], &[Passes]).lazy(logical::switch_value),
        "XOR" => repeats(logical::fn_xor, &[], &[Cells]).errors(PropagateRanges),
        "DATE" => repeats(date_time::fn_date, &[], &[Value]),
        "TODAY" => repeats(date_time::fn_today, &[], &[Value]),
        "NOW" => repeats(date_time::fn_now, &[], &[Value]),
        "YEAR" => repeats(date_time::fn_year, &[], &[Value]),
        "MONTH" => repeats(date_time::fn_month, &[], &[Value]),
        "DAY" => repeats(date_time::fn_day, &[], &[Value]),
        "HOUR" => repeats(date_time::fn_hour, &[], &[Value]),
        "MINUTE" => repeats(date_time::fn_minute, &[], &[Value]),
        "SECOND" => repeats(date_time::fn_second, &[], &[Value]),
        "DATEDIF" => repeats(date_time::fn_datedif, &[], &[Value]),
        "EDATE" => repeats(date_time::fn_edate, &[], &[NoReference]),
        "EOMONTH" => repeats(date_time::fn_eomonth, &[], &[NoReference]),
        "DATEVALUE" => repeats(date_time::fn_datevalue, &[], &[Value]),
        "WEEKDAY" => repeats(date_time::fn_weekday, &[], &[Value]),
        "WEEKNUM" => repeats(date_time::fn_weeknum, &[], &[NoReference]),
        "NETWORKDAYS" => takes(
            date_time::fn_networkdays,
            &[NoReference, NoReference, Cells],
        )
        .unions(Unions::Error("#VALUE!")),
        "WORKDAY" => takes(date_time::fn_workday, &[NoReference, NoReference, Cells])
            .unions(Unions::Error("#VALUE!")),
        "VLOOKUP" => takes(lookup::fn_vlookup, &[Element, Table, Selector, Element]),
        "HLOOKUP" => {
            takes(lookup::fn_hlookup, &[Element, Table, Selector, Element]).unions(Unions::Unknown)
        }
        "INDEX" => takes(lookup::fn_index, &[ArrayTable, Element, Element, Element])
            .values(lookup::index_value)
            .unions(Unions::Areas),
        "MATCH" => takes(lookup::fn_match, &[Value, Table, Value]),
        "LOOKUP" => takes(lookup::fn_lookup, &[Value, ArrayTable, ArrayTable]),
        "ROW" => takes(lookup::fn_row, &[Position]).values(lookup::row_value),
        "COLUMN" => takes(lookup::fn_column, &[Position]).values(lookup::column_value),
        "ROWS" => takes(lookup::fn_rows, &[Array]).unions(Unions::Error("#REF!")),
        "COLUMNS" => takes(lookup::fn_columns, &[Array]).unions(Unions::Error("#REF!")),
        "CHOOSE" => repeats(lookup::fn_choose, &[Stops], &[Passes]).lazy(logical::choose_value),
        "ADDRESS" => repeats(lookup::fn_address, &[], &[Value]),
        "FV" => repeats(financial::fn_fv, &[], &[Value]),
        "PV" => repeats(financial::fn_pv, &[], &[Value]),
        "NPV" => repeats(financial::fn_npv, &[Value], &[Cells]),
        "IRR" => takes(financial::fn_irr, &[Array, Value]).unions(Unions::Values),
        "PMT" => repeats(financial::fn_pmt, &[], &[Value]),
        "IPMT" => repeats(financial::fn_ipmt, &[], &[Value]),
        "PPMT" => repeats(financial::fn_ppmt, &[], &[Value]),
        "RATE" => repeats(financial::fn_rate, &[], &[Value]),
        "NPER" => repeats(financial::fn_nper, &[], &[Value]),
        "DB" => repeats(financial::fn_db, &[], &[Value]),
        "DDB" => repeats(financial::fn_ddb, &[], &[Value]),
        "SLN" => repeats(financial::fn_sln, &[], &[Value]),
        "SYD" => repeats(financial::fn_syd, &[], &[Value]),
        "EFFECT" => repeats(financial::fn_effect, &[], &[NoReference]),
        "NOMINAL" => repeats(financial::fn_nominal, &[], &[NoReference]),
        "DOLLARDE" => repeats(financial::fn_dollarde, &[], &[NoReference]),
        "DOLLARFR" => repeats(financial::fn_dollarfr, &[], &[NoReference]),
        "CUMIPMT" => repeats(financial::fn_cumipmt, &[], &[NoReference]),
        "CUMPRINC" => repeats(financial::fn_cumprinc, &[], &[NoReference]),
        "XNPV" => takes(financial::fn_xnpv, &[NoReference, Cells, Cells]).unions(Unions::Unknown),
        "XIRR" => takes(financial::fn_xirr, &[Cells, Cells, NoReference]).unions(Unions::Unknown),
        "BIN2DEC" => repeats(engineering::fn_bin2dec, &[], &[NoReference]),
        "BIN2HEX" => repeats(engineering::fn_bin2hex, &[], &[NoReference]),
        "BIN2OCT" => repeats(engineering::fn_bin2oct, &[], &[NoReference]),
        "DEC2BIN" => repeats(engineering::fn_dec2bin, &[], &[NoReference]),
        "DEC2HEX" => repeats(engineering::fn_dec2hex, &[], &[NoReference]),
        "DEC2OCT" => repeats(engineering::fn_dec2oct, &[], &[NoReference]),
        "HEX2BIN" => repeats(engineering::fn_hex2bin, &[], &[NoReference]),
        "HEX2DEC" => repeats(engineering::fn_hex2dec, &[], &[NoReference]),
        "HEX2OCT" => repeats(engineering::fn_hex2oct, &[], &[NoReference]),
        "OCT2BIN" => repeats(engineering::fn_oct2bin, &[], &[NoReference]),
        "OCT2DEC" => repeats(engineering::fn_oct2dec, &[], &[NoReference]),
        "OCT2HEX" => repeats(engineering::fn_oct2hex, &[], &[NoReference]),
        "DELTA" => repeats(engineering::fn_delta, &[], &[NoReference]),
        "GESTEP" => repeats(engineering::fn_gestep, &[], &[NoReference]),
        "ERF" => repeats(engineering::fn_erf, &[], &[NoReference]),
        "ERFC" => repeats(engineering::fn_erfc, &[], &[NoReference]),
        "COMPLEX" => repeats(engineering::fn_complex, &[], &[NoReference]),
        "IMREAL" => repeats(engineering::fn_imreal, &[], &[NoReference]),
        "IMAGINARY" => repeats(engineering::fn_imaginary, &[], &[NoReference]),
        "IMABS" => repeats(engineering::fn_imabs, &[], &[NoReference]),
        "IMARGUMENT" => repeats(engineering::fn_imargument, &[], &[NoReference]),
        "IMCONJUGATE" => repeats(engineering::fn_imconjugate, &[], &[NoReference]),
        "IMSUM" => repeats(engineering::fn_imsum, &[], &[Cells])
            .errors(Receive)
            .unions(Unions::Error("#VALUE!")),
        "IMSUB" => repeats(engineering::fn_imsub, &[], &[NoReference]),
        "IMPRODUCT" => repeats(engineering::fn_improduct, &[], &[Cells])
            .errors(Receive)
            .unions(Unions::Error("#VALUE!")),
        "IMDIV" => repeats(engineering::fn_imdiv, &[], &[NoReference]),
        "IMPOWER" => repeats(engineering::fn_impower, &[], &[NoReference]),
        "IMSQRT" => repeats(engineering::fn_imsqrt, &[], &[NoReference]),
        "CONVERT" => repeats(engineering::fn_convert, &[], &[NoReference]),
        "BESSELI" => repeats(engineering::fn_besseli, &[], &[NoReference]),
        "BESSELJ" => repeats(engineering::fn_besselj, &[], &[NoReference]),
        "BESSELK" => repeats(engineering::fn_besselk, &[], &[NoReference]),
        "BESSELY" => repeats(engineering::fn_bessely, &[], &[NoReference]),
        name => return FAMILIES.iter().find_map(|family| family(name)),
    })
}

/// The functions that are listed in files of their own.
const FAMILIES: [fn(&str) -> Option<Builtin>; 15] = [
    math_trig::lookup,
    matrix::lookup,
    stat_basic::lookup,
    stat_dist::lookup,
    stat_regression::lookup,
    text_ext::lookup,
    date_ext::lookup,
    financial_ext::lookup,
    engineering_ext::lookup,
    database::lookup,
    dynamic_array::lookup,
    aggregate::lookup,
    reference_info::lookup,
    reference::lookup,
    lambda::lookup,
];
