//! SUBTOTAL and AGGREGATE.

use crate::cell::CellValue;
use crate::error::{Error, Result};
use crate::formula::ast::{ArrayConstant, Expr, ReleaseOnDrop};
use crate::formula::eval::{
    finite_number, range_allocation_error, reference_number, ErrorArguments, Evaluator,
};
use crate::formula::functions::conversion::snapped_floor;
use crate::formula::functions::table::{builtin, gives_array, Builtin, Parameter, Unions};
use crate::formula::functions::{check_arg_count, error_code, range_arg};
use crate::formula::parser::parse_formula_with_budget;
use crate::formula::value::{
    calls_one_of, Lease, Mode, Operand, Reference, ReferenceArea, Value as FormulaValue,
};

/// The function `name` of this family, given in uppercase and without a
/// prefix.
pub(super) fn lookup(name: &str) -> Option<Builtin> {
    use Parameter::{Array, Cells, Reference, Value};
    Some(match name {
        "AGGREGATE" => gives_array(aggregate_value, &[Cells, Cells, Array], &[Cells])
            .errors(ErrorArguments::Receive)
            .unions(Unions::Areas),
        "SUBTOTAL" => gives_array(subtotal_value, &[Value], &[Reference])
            .errors(ErrorArguments::Receive)
            .unions(Unions::Areas),
        _ => return None,
    })
}

/// The functions behind the function numbers 1 to 19. Those from
/// [`FIRST_RANKED`] on take an array and the number k.
const FUNCTIONS: [&str; 19] = [
    "AVERAGE",
    "COUNT",
    "COUNTA",
    "MAX",
    "MIN",
    "PRODUCT",
    "STDEV",
    "STDEVP",
    "SUM",
    "VAR",
    "VARP",
    "MEDIAN",
    "MODE",
    "LARGE",
    "SMALL",
    "PERCENTILE",
    "QUARTILE",
    "PERCENTILE.EXC",
    "QUARTILE.EXC",
];

/// The first function number with the argument k.
const FIRST_RANKED: i16 = 14;

/// The last function number of SUBTOTAL, without the 100 that leaves out
/// hidden rows.
const LAST_SUBTOTAL: i16 = 11;

/// The failure that becomes the error value `code`.
fn failure(code: &str) -> Error {
    Error::FormulaError(code.to_string())
}

/// Which cells in hidden rows a total leaves out.
#[derive(Clone, Copy)]
enum HiddenRows {
    None,
    /// Those of a sheet with an active filter. Excel does not tell the rows that
    /// the filter hides from others there.
    Filtered,
    All,
}

/// The cells that a total leaves out.
#[derive(Clone, Copy)]
struct LeftOut {
    hidden: HiddenRows,
    /// The cells whose formulas call SUBTOTAL or AGGREGATE.
    totals: bool,
    errors: bool,
}

/// SUBTOTAL(function_num, ref1, ...) - the function 1 to 11, or 101 to 111
/// without hidden rows, of the cells that are no totals themselves
fn subtotal_value(args: &[Expr], ctx: &mut Evaluator, _: Mode) -> Result<FormulaValue> {
    check_arg_count("SUBTOTAL", args, 2, 255)?;
    let [number, references @ ..] = args else {
        return Err(failure("#VALUE!"));
    };
    let number = ctx.eval_expr(number)?;
    let (number, hidden) = match whole_number(&number, ctx)? {
        number if number > 100 => (number - 100, HiddenRows::All),
        number => (number, HiddenRows::Filtered),
    };
    if !(1..=LAST_SUBTOTAL).contains(&number) {
        return Err(failure("#VALUE!"));
    }
    let left_out = LeftOut {
        hidden,
        totals: true,
        errors: false,
    };
    let values = referenced_values(references, left_out, ctx)?;
    total(number, values, None, ctx).map(FormulaValue::Scalar)
}

/// AGGREGATE(function_num, options, ref1, ...) or AGGREGATE(function_num,
/// options, array, k) - the function 1 to 19 without the values that the
/// options 0 to 7 leave out. Arrays of numbers, options, and k give an array.
fn aggregate_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<FormulaValue> {
    check_arg_count("AGGREGATE", args, 3, 255)?;
    let [number, options, values @ ..] = args else {
        return Err(failure("#VALUE!"));
    };
    let mut operands = vec![
        ctx.eval_operand(number, mode)?,
        ctx.eval_operand(options, mode)?,
    ];
    if let [_, k] = values {
        if may_be_ranked(&operands[0], ctx) {
            operands.push(rank_operand(k, ctx, mode)?);
        }
    }
    if operands
        .iter()
        .all(|operand| matches!(operand, Operand::Scalar(_)))
    {
        return aggregate_element(&operands, (0, 0), values, ctx).map(FormulaValue::Scalar);
    }
    ctx.fill_array(&operands, |ctx, row, column| {
        aggregate_element(&operands, (row, column), values, ctx)
    })
}

/// Whether a function number in `numbers` is one of a function with the
/// argument k.
fn may_be_ranked(numbers: &Operand, ctx: &Evaluator) -> bool {
    let is_ranked =
        |value: &CellValue| whole_number(value, ctx).is_ok_and(|number| number >= FIRST_RANKED);
    match numbers {
        Operand::Scalar(value) => is_ranked(value),
        Operand::Array(array) => array.values().iter().any(is_ranked),
    }
}

/// The argument k of AGGREGATE. A range gives its first cell in an array
/// formula, and the cell in the row or column of the formula in an ordinary one.
/// An error value in that cell is #VALUE!.
fn rank_operand(k: &Expr, ctx: &mut Evaluator, mode: Mode) -> Result<Operand> {
    let Some(reference) = Reference::of_argument(k) else {
        return ctx.eval_operand(k, mode);
    };
    let value = match (reference.only_area(), mode) {
        (Some(area), Mode::Formula | Mode::Cells) => ctx.read_cell(area, 0)?,
        _ => ctx
            .settle(FormulaValue::Reference(reference), Mode::Cell)?
            .into_first(),
    };
    Ok(Operand::Scalar(match error_code(&value) {
        Some(_) => CellValue::Error("#VALUE!".to_string()),
        None => value,
    }))
}

/// The result of AGGREGATE for the element at `position` of `operands`, the
/// function number, the options, and k if there is one, over `args`, the
/// arguments after the options.
fn aggregate_element(
    operands: &[Operand],
    (row, column): (usize, usize),
    args: &[Expr],
    ctx: &mut Evaluator,
) -> Result<CellValue> {
    let element = |index: usize| match operands.get(index) {
        Some(operand) => operand
            .get(row, column)
            .cloned()
            .ok_or_else(|| failure("#N/A")),
        None => Err(failure("#VALUE!")),
    };
    let number = whole_number(&element(0)?, ctx)?;
    let options = whole_number(&element(1)?, ctx)?;
    if let Some(code) = args.iter().find_map(Expr::error_code) {
        return Err(failure(code));
    }
    if !(1..=FUNCTIONS.len() as i16).contains(&number) || !(0..=7).contains(&options) {
        return Err(failure("#VALUE!"));
    }
    let left_out = LeftOut {
        hidden: if options & 1 == 0 {
            HiddenRows::None
        } else {
            HiddenRows::All
        },
        totals: options < 4,
        errors: options & 2 != 0,
    };
    if number < FIRST_RANKED {
        let values = referenced_values(args, left_out, ctx)?;
        return total(number, values, None, ctx);
    }
    let [array, _] = args else {
        return Err(failure("#VALUE!"));
    };
    let k = element(2)?;
    if let Some(code) = error_code(&k) {
        return Err(failure(code));
    }
    let k = ctx.number(&k)?;
    let (values, _lease) = array_values(array, left_out, ctx)?;
    total(number, values, Some(k), ctx)
}

/// The number that `value` stands for, rounded down by [`snapped_floor`]. One outside
/// the range of the type becomes the nearest number inside, which is no function
/// number or option either.
fn whole_number(value: &CellValue, ctx: &Evaluator) -> Result<i16> {
    if let Some(code) = error_code(value) {
        return Err(failure(code));
    }
    Ok(snapped_floor(ctx.number(value)?) as i16)
}

/// The result of the function `number` for `values`, which are not blank, and
/// `k`. Text and logical values among them do not count as numbers. The first
/// error value is the result, except of COUNT and COUNTA.
fn total(
    number: i16,
    values: Vec<CellValue>,
    k: Option<f64>,
    ctx: &mut Evaluator,
) -> Result<CellValue> {
    let index = usize::try_from(number - 1).unwrap_or(usize::MAX);
    let Some((name, function)) = FUNCTIONS
        .get(index)
        .and_then(|&name| Some((name, builtin(name)?)))
    else {
        return Err(failure("#VALUE!"));
    };
    match name {
        "COUNTA" => return Ok(CellValue::Number(values.len() as f64)),
        "COUNT" => {
            let numbers = values.iter().filter_map(reference_number);
            return Ok(CellValue::Number(numbers.count() as f64));
        }
        _ => {}
    }
    if let Some(code) = values.iter().find_map(error_code) {
        return Err(failure(code));
    }
    let values = if values.is_empty() {
        vec![CellValue::Empty]
    } else {
        values
    };
    let Some(array) = ArrayConstant::new(1, values) else {
        return Err(failure("#VALUE!"));
    };
    let mut arguments = vec![Expr::Array(array)];
    arguments.extend(k.map(Expr::Number));
    // Nothing checks the elements of an array result afterwards.
    Ok(match (function.func)(&arguments, ctx)? {
        CellValue::Number(number) => finite_number(number),
        value => value,
    })
}

/// The values of the cells in `args`, which are references, without blank ones
/// and those in `left_out`. Anything else is #VALUE!, or its own error value.
fn referenced_values(
    args: &[Expr],
    left_out: LeftOut,
    ctx: &mut Evaluator,
) -> Result<Vec<CellValue>> {
    let mut values = Vec::new();
    for arg in args {
        let Some(reference) = Reference::of_argument(arg) else {
            return Err(failure(arg.error_code().unwrap_or("#VALUE!")));
        };
        for area in reference.areas() {
            add_cells(&mut values, area, left_out, ctx)?;
        }
    }
    Ok(values)
}

/// The values of `arg`, a reference, an array, or one value, without blank ones
/// and those in `left_out`, with what counts them as alive. An error value that is no
/// element of an array is the result.
fn array_values(
    arg: &Expr,
    left_out: LeftOut,
    ctx: &mut Evaluator,
) -> Result<(Vec<CellValue>, Option<Lease>)> {
    if Reference::of_argument(arg).is_some() {
        let values = referenced_values(std::slice::from_ref(arg), left_out, ctx)?;
        return Ok((values, None));
    }
    if let Some(code) = arg.error_code() {
        return Err(failure(code));
    }
    let view = range_arg(arg, ctx)?;
    // The rows that the array holds once are written out here.
    let count = view.non_empty_count();
    let lease = ctx.hold_elements(count)?;
    let count = usize::try_from(count).unwrap_or(usize::MAX);
    let mut values = Vec::new();
    values
        .try_reserve(count)
        .map_err(|_| range_allocation_error())?;
    let kept = view
        .non_empty()
        .map(|(_, value)| value)
        .filter(|value| !(left_out.errors && error_code(value).is_some()));
    values.extend(kept.map(without_text));
    Ok((values, Some(lease)))
}

/// Adds the values of the cells in `area` to `values`, without blank ones and
/// those in `left_out`.
fn add_cells(
    values: &mut Vec<CellValue>,
    area: &ReferenceArea,
    left_out: LeftOut,
    ctx: &mut Evaluator,
) -> Result<()> {
    let view = range_arg(&area.to_expr()?, ctx)?;
    let count = usize::try_from(view.non_empty_count()).unwrap_or(usize::MAX);
    values
        .try_reserve(count)
        .map_err(|_| range_allocation_error())?;
    ctx.charge_evaluation_work(view.non_empty_count())?;
    let sheet = match &area.sheet {
        Some(sheet) => sheet.clone(),
        None => ctx.current_sheet().to_string(),
    };
    let workbook = ctx.workbook();
    let skips_hidden = workbook.is_some_and(|workbook| match left_out.hidden {
        HiddenRows::None => false,
        HiddenRows::Filtered => workbook.is_filtered(&sheet),
        HiddenRows::All => true,
    });
    let width = area.area.width();
    let mut last_row = None;
    for (offset, value) in view.non_empty() {
        let row = area.area.min_row + (offset / width) as u32;
        let is_shown = match last_row {
            Some((last, is_shown)) if last == row => is_shown,
            _ => !workbook
                .is_some_and(|workbook| skips_hidden && workbook.is_row_hidden(&sheet, row)),
        };
        last_row = Some((row, is_shown));
        if !is_shown || left_out.errors && error_code(value).is_some() {
            continue;
        }
        if let Some(workbook) = workbook.filter(|_| left_out.totals) {
            let col = area.area.min_col + (offset % width) as u32;
            let formula = workbook.cell_formula(&sheet, col, row)?;
            let text = formula.and_then(|formula| formula.text);
            if let Some(text) = text {
                if calls_total(&text, ctx)? {
                    continue;
                }
            }
        }
        values.push(without_text(value));
    }
    Ok(())
}

/// `value` as a total takes it. COUNTA counts a text and no other function uses one, as
/// with a logical value, which stands for it without a copy.
fn without_text(value: &CellValue) -> CellValue {
    match value {
        CellValue::String(_) | CellValue::RichString(_) => CellValue::Bool(false),
        value => value.clone(),
    }
}

/// Whether `formula` contains a call of SUBTOTAL or AGGREGATE, also in a part
/// that is not calculated. The stored result stays when a formula with one of the names
/// cannot be read.
fn calls_total(formula: &str, ctx: &Evaluator) -> Result<bool> {
    const TOTALS: &[&str] = &["AGGREGATE", "SUBTOTAL"];
    // Few formulas have one of the names, so that only those are parsed.
    let holds = |name: &&str| {
        let mut words = formula.as_bytes().windows(name.len());
        words.any(|word| word.eq_ignore_ascii_case(name.as_bytes()))
    };
    if !TOTALS.iter().any(holds) {
        return Ok(false);
    }
    match parse_formula_with_budget(formula, &ctx.budget) {
        Ok(expr) => Ok(calls_one_of(&ReleaseOnDrop(expr), TOTALS)),
        Err(error @ Error::ResourceLimitExceeded(_)) => Err(error),
        Err(_) => Err(ctx.cannot_calculate("a total over a formula that cannot be read")),
    }
}
