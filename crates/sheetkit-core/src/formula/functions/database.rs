//! Database functions: DSUM, DGET, and others.

use std::borrow::Cow;
use std::collections::hash_map::{Entry, HashMap};

use crate::cell::CellValue;
use crate::error::{Error, Result};
use crate::formula::ast::{CellReference, Expr, InlineStack, ReleaseOnDrop, TableRows};
use crate::formula::eval::{
    coerce_to_bool, coerce_to_string, compare_text, finite_number, range_allocation_error,
    reference_number, text_bytes, ErrorArguments, Evaluator, RangeView,
};
use crate::formula::functions::conversion::snapped_floor;
use crate::formula::functions::reads::unwrapped;
use crate::formula::functions::table::{takes, Builtin, Parameter};
use crate::formula::functions::{
    check_arg_count, error_code, is_text, matches_prepared_criteria, prepare_criteria, range_arg,
    stat_basic, FunctionFn, PreparedCriteria,
};
use crate::formula::parser::parse_formula;
use crate::formula::value::{Reference, ReferenceArea};
use crate::utils::constants::MAX_ROWS;

/// The function `name` of this family, given in uppercase and without a
/// prefix.
pub(super) fn lookup(name: &str) -> Option<Builtin> {
    Some(match name {
        "DAVERAGE" => with_errors(fn_daverage),
        "DCOUNT" => with_errors(fn_dcount),
        "DCOUNTA" => with_errors(fn_dcounta),
        "DGET" => with_errors(fn_dget),
        "DMAX" => with_errors(fn_dmax),
        "DMIN" => with_errors(fn_dmin),
        "DPRODUCT" => with_errors(fn_dproduct),
        "DSTDEV" => with_errors(fn_dstdev),
        "DSTDEVP" => with_errors(fn_dstdevp),
        "DSUM" => with_errors(fn_dsum),
        "DVAR" => with_errors(fn_dvar),
        "DVARP" => with_errors(fn_dvarp),
        _ => return None,
    })
}

/// A database function with the body `function`, which reads errors in the
/// place of the field itself.
fn with_errors(function: FunctionFn) -> Builtin {
    use Parameter::{NoReference, Reference};
    takes(function, &[Reference, NoReference, Reference]).errors(ErrorArguments::Receive)
}

/// The cell error `code` in place of a value.
fn error<T>(code: &str) -> Result<T> {
    Err(Error::FormulaError(code.to_string()))
}

/// The column, counted from 0, whose name in the first row of `database` is
/// `name` in any case, or `None`. An empty name is that of a blank cell.
///
/// Charges the comparisons with their texts before they run.
fn column_of(database: &RangeView, name: &str, ctx: &Evaluator) -> Result<Option<u64>> {
    let width = database.area().width();
    ctx.charge_evaluation_work(width)?;
    if name.is_empty() {
        return Ok((0..width).find(|offset| name_in(database.get(*offset)).is_empty()));
    }
    let headers = || {
        database
            .non_empty()
            .take_while(|(offset, _)| *offset < width)
    };
    let work = headers().fold(0_u64, |work, (_, header)| {
        work.saturating_add(text_bytes(header).min(name.len() as u64))
    });
    ctx.charge_match_work(work)?;
    Ok(headers()
        .find(|(_, header)| compare_text(&name_in(header), name).is_eq())
        .map(|(offset, _)| offset))
}

/// The name of a column in the cell `header`.
fn name_in(header: &CellValue) -> Cow<'_, str> {
    match header {
        CellValue::String(text) => Cow::Borrowed(text),
        header => Cow::Owned(coerce_to_string(header)),
    }
}

/// The column that the argument `field` selects, by its name or its number
/// from 1 on; `None` for an omitted argument. #VALUE! for one that selects no
/// column, such as a blank cell.
fn field_column(field: &Expr, database: &RangeView, ctx: &mut Evaluator) -> Result<Option<u64>> {
    if matches!(field, Expr::Missing) {
        return Ok(None);
    }
    // Excel tells an error in a cell from one given directly.
    let is_cell = matches!(unwrapped(field), Expr::CellRef(_));
    let field = ctx.eval_expr(field)?;
    if let Some(code) = error_code(&field) {
        return error(if is_cell { "#VALUE!" } else { code });
    }
    let column = if is_text(&field) {
        column_of(database, &coerce_to_string(&field), ctx)?
    } else {
        let number = snapped_floor(ctx.number(&field)?);
        (number >= 1.0 && number <= database.area().width() as f64).then(|| number as u64 - 1)
    };
    match column {
        Some(column) => Ok(Some(column)),
        None => error("#VALUE!"),
    }
}

/// What a criteria cell asks of a record.
enum Condition {
    /// The value in a column matches.
    Column(u64, PreparedCriteria<'static>),
    /// Something that no record has.
    Never,
}

impl Condition {
    /// Reads the criteria cell `value` below the name of the field `column`, or
    /// `None` when it asks nothing. Without such a field the value itself tells
    /// whether every record is selected or none; `formula` gives the formula of the
    /// cell then.
    fn read(
        column: Option<u64>,
        value: &CellValue,
        ctx: &Evaluator,
        formula: impl FnOnce() -> Result<Option<String>>,
    ) -> Result<Option<Self>> {
        if let Some(column) = column {
            return Ok(Some(Self::Column(column, criterion(value, ctx)?)));
        }
        // Excel calculates such a formula again for every record.
        if formula()?.is_some_and(|formula| moves_with_rows(&formula)) {
            return Err(
                ctx.cannot_calculate("a criterion that is a formula with relative references")
            );
        }
        let selects_all = coerce_to_bool(value).unwrap_or(false);
        Ok((!selects_all).then_some(Self::Never))
    }

    /// Whether the record that begins at the offset `first` meets the condition.
    fn is_met(&self, database: &RangeView, first: u64, ctx: &Evaluator) -> Result<bool> {
        match self {
            Self::Column(column, criteria) => {
                matches_prepared_criteria(database.get(first + column), criteria, ctx)
            }
            Self::Never => Ok(false),
        }
    }
}

/// Whether the result of `formula` may change when it is copied to another row. A
/// formula that is not understood, or that holds a name, may.
fn moves_with_rows(formula: &str) -> bool {
    let Ok(expr) = parse_formula(formula) else {
        return true;
    };
    let expr = ReleaseOnDrop(expr);
    let is_relative = |start: &CellReference, end: &CellReference| {
        let is_whole_column = start.row.min(end.row) == 1 && start.row.max(end.row) == MAX_ROWS;
        !(start.abs_row && end.abs_row || is_whole_column)
    };
    let mut stack = InlineStack::new(&*expr);
    stack.push(&*expr);
    while let Some(expr) = stack.pop() {
        match expr {
            Expr::CellRef(cell) if is_relative(cell, cell) => return true,
            Expr::Range { start, end } if is_relative(start, end) => return true,
            Expr::SheetSpan(span) if is_relative(&span.start, &span.end) => return true,
            Expr::TableRef(table) if table.rows == TableRows::ThisRow => return true,
            Expr::Name(_) | Expr::NameValue(_) | Expr::Call { .. } => return true,
            // ROW() tells the place of its own cell; TRUE() does not.
            Expr::Function { name, args } if args.is_empty() => {
                if !matches!(
                    name.to_ascii_uppercase().as_str(),
                    "TRUE" | "FALSE" | "NA" | "PI"
                ) {
                    return true;
                }
            }
            Expr::Function { args, .. } => args.iter().for_each(|arg| stack.push(arg)),
            Expr::BinaryOp { left, right, .. } | Expr::ReferenceOp { left, right, .. } => {
                stack.push(left);
                stack.push(right);
            }
            Expr::UnaryOp { operand, .. } | Expr::Paren(operand) => stack.push(operand),
            _ => {}
        }
    }
    false
}

/// The texts that stand for the error values as criteria.
const ERROR_CODES: [&str; 7] = [
    "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A",
];

/// The pattern for the texts that begin with `text`. `~` is an ordinary character
/// unless `text` holds `*` or `?`, and counts for nothing at the end of such a
/// text.
fn prefix_pattern(text: &str) -> String {
    if !text.contains(['*', '?']) {
        return format!("{}*", text.replace('~', "~~"));
    }
    let tildes = text.len() - text.trim_end_matches('~').len();
    let kept = text.len() - tildes % 2;
    format!("{}*", &text[..kept])
}

/// Prepares the criterion in the cell `value`. Text without an operator matches
/// every text that begins with it.
fn criterion(value: &CellValue, ctx: &Evaluator) -> Result<PreparedCriteria<'static>> {
    let mut value = value.clone();
    if is_text(&value) {
        let text = coerce_to_string(&value);
        let is_prefix = !text.starts_with(['=', '<', '>'])
            && !ERROR_CODES
                .iter()
                .any(|code| code.eq_ignore_ascii_case(&text))
            && coerce_to_bool(&value).is_err()
            && ctx.number(&value).is_err();
        if is_prefix {
            value = CellValue::String(prefix_pattern(&text));
        }
    }
    prepare_criteria(value, ctx)
}

/// The formula of the cell at `offset` in the range `arg`, or `None` for a cell
/// with a constant and outside of a workbook.
fn formula_at(arg: &Expr, offset: u64, ctx: &Evaluator) -> Result<Option<String>> {
    let Some(workbook) = ctx.workbook() else {
        return Ok(None);
    };
    let reference = Reference::of_argument(arg);
    let Some(ReferenceArea { sheet, area }) = reference.as_ref().and_then(|r| r.areas().first())
    else {
        return Err(ctx.cannot_calculate("a criterion without a field in a calculated range"));
    };
    let sheet = sheet.as_deref().unwrap_or(ctx.current_sheet());
    let (row, col) = (offset / area.width(), offset % area.width());
    let formula = workbook
        .cell_formula(sheet, area.min_col + col as u32, area.min_row + row as u32)?
        .and_then(|formula| formula.text);
    ctx.charge_evaluation_work(formula.as_ref().map_or(1, |formula| formula.len() as u64))?;
    Ok(formula)
}

/// The rows of a criteria range: a record is selected when it meets every
/// condition of at least one row.
struct Conditions {
    rows: Vec<Vec<Condition>>,
}

impl Conditions {
    /// Reads the criteria range `arg` with the values `view`, whose first row
    /// names columns of `database`.
    fn read(arg: &Expr, view: &RangeView, database: &RangeView, ctx: &Evaluator) -> Result<Self> {
        let width = view.area().width();
        // The field of each column of the criteria that has a condition.
        let mut fields: HashMap<u64, Option<u64>> = HashMap::new();
        let mut rows: Vec<Vec<Condition>> = Vec::new();
        let mut current = 0;
        for (offset, value) in view.non_empty().skip_while(|(offset, _)| *offset < width) {
            if current != offset / width {
                current = offset / width;
                rows.try_reserve(1).map_err(|_| range_allocation_error())?;
                rows.push(Vec::new());
            }
            ctx.charge_evaluation_work(1)?;
            let field = match fields.entry(offset % width) {
                Entry::Occupied(field) => *field.get(),
                Entry::Vacant(field) => {
                    let name = name_in(view.get(offset % width));
                    let column = if name.is_empty() {
                        None
                    } else {
                        column_of(database, &name, ctx)?
                    };
                    *field.insert(column)
                }
            };
            let condition = Condition::read(field, value, ctx, || formula_at(arg, offset, ctx))?;
            if let Some(row) = rows.last_mut() {
                row.extend(condition);
            }
        }
        // A blank row selects every record.
        if (rows.len() as u64) < view.area().height().saturating_sub(1) {
            rows.push(Vec::new());
        }
        Ok(Self { rows })
    }

    /// Whether the record that begins at the offset `first` is selected.
    fn select(&self, database: &RangeView, first: u64, ctx: &Evaluator) -> Result<bool> {
        for conditions in &self.rows {
            ctx.charge_evaluation_work(conditions.len() as u64 + 1)?;
            let mut is_met = true;
            for condition in conditions {
                is_met = condition.is_met(database, first, ctx)?;
                if !is_met {
                    break;
                }
            }
            if is_met {
                return Ok(true);
            }
        }
        Ok(false)
    }
}

/// The table that a database function reads and the records that it selects.
struct Selection {
    database: RangeView,
    conditions: Conditions,
    /// The column of the field, or `None` when it is omitted.
    field: Option<u64>,
}

impl Selection {
    /// Reads the arguments of the function `name`. #VALUE! for a database or
    /// criteria without a row below the names.
    fn read(name: &str, args: &[Expr], ctx: &mut Evaluator) -> Result<Self> {
        check_arg_count(name, args, 3, 3)?;
        let database = range_arg(&args[0], ctx)?;
        let field = field_column(&args[1], &database, ctx)?;
        let criteria = range_arg(&args[2], ctx)?;
        if database.area().height() < 2 || criteria.area().height() < 2 {
            return error("#VALUE!");
        }
        let conditions = Conditions::read(&args[2], &criteria, &database, ctx)?;
        Ok(Self {
            database,
            conditions,
            field,
        })
    }

    /// Calls `visit` with the first offset of every selected record that is not
    /// blank.
    fn for_records(&self, ctx: &Evaluator, mut visit: impl FnMut(u64) -> Result<()>) -> Result<()> {
        let width = self.database.area().width();
        let mut last = 0;
        for (offset, _) in self.database.non_empty() {
            let row = offset / width;
            if row == last {
                continue;
            }
            last = row;
            if self.conditions.select(&self.database, row * width, ctx)? {
                visit(row * width)?;
            }
        }
        Ok(())
    }

    /// The number of selected records, blank ones included.
    fn count(&self, ctx: &Evaluator) -> Result<u64> {
        let mut count = 0;
        self.for_records(ctx, |_| {
            count += 1;
            Ok(())
        })?;
        // The number of rows with values below the names, and a blank row.
        let (width, height) = (self.database.area().width(), self.database.area().height());
        let (mut filled, mut last, mut blank) = (0, 0, None);
        for (offset, _) in self.database.non_empty() {
            let row = offset / width;
            if row != last {
                if row > last + 1 {
                    blank = Some(last + 1);
                }
                filled += 1;
                last = row;
            }
        }
        if last + 1 < height {
            blank = Some(last + 1);
        }
        if let Some(row) = blank {
            if self.conditions.select(&self.database, row * width, ctx)? {
                count += height - 1 - filled;
            }
        }
        Ok(count)
    }

    /// Calls `visit` with every value of the field in the selected records that
    /// is not blank. #VALUE! when the field is omitted.
    fn for_values(
        &self,
        ctx: &Evaluator,
        mut visit: impl FnMut(&CellValue) -> Result<()>,
    ) -> Result<()> {
        let Some(field) = self.field else {
            return error("#VALUE!");
        };
        self.for_records(ctx, |record| match self.database.get(record + field) {
            CellValue::Empty => Ok(()),
            value => visit(value),
        })
    }
}

/// The numbers of the field in the selected records. An error among them is
/// the result.
fn numbers(name: &str, args: &[Expr], ctx: &mut Evaluator) -> Result<Vec<f64>> {
    let selection = Selection::read(name, args, ctx)?;
    let mut numbers = Vec::new();
    selection.for_values(ctx, |value| {
        if let Some(code) = error_code(value) {
            return error(code);
        }
        if let Some(number) = reference_number(value) {
            numbers
                .try_reserve(1)
                .map_err(|_| range_allocation_error())?;
            numbers.push(number);
        }
        Ok(())
    })?;
    Ok(numbers)
}

/// The number of values of the field that `is_counted` accepts, or of the
/// selected records when the field is omitted.
fn count(
    name: &str,
    args: &[Expr],
    ctx: &mut Evaluator,
    is_counted: fn(&CellValue) -> bool,
) -> Result<CellValue> {
    let selection = Selection::read(name, args, ctx)?;
    let mut count = 0;
    if selection.field.is_none() {
        count = selection.count(ctx)?;
    } else {
        selection.for_values(ctx, |value| {
            count += u64::from(is_counted(value));
            Ok(())
        })?;
    }
    Ok(CellValue::Number(count as f64))
}

/// DAVERAGE(database, field, criteria) - mean of the selected numbers
fn fn_daverage(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let numbers = numbers("DAVERAGE", args, ctx)?;
    if numbers.is_empty() {
        return error("#DIV/0!");
    }
    Ok(finite_number(
        numbers.iter().sum::<f64>() / numbers.len() as f64,
    ))
}

/// DCOUNT(database, field, criteria) - count of the selected numbers, or of
/// the selected records when the field is omitted
fn fn_dcount(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    count("DCOUNT", args, ctx, |value| {
        reference_number(value).is_some()
    })
}

/// DCOUNTA(database, field, criteria) - count of the selected values that are
/// not blank, or of the selected records when the field is omitted
fn fn_dcounta(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    count("DCOUNTA", args, ctx, |_| true)
}

/// DGET(database, field, criteria) - the only selected value that is not
/// blank: #VALUE! for none, #NUM! for several
fn fn_dget(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let selection = Selection::read("DGET", args, ctx)?;
    let mut found = None;
    selection.for_values(ctx, |value| {
        if found.is_some() {
            return error("#NUM!");
        }
        found = Some(value.clone());
        Ok(())
    })?;
    match found {
        Some(value) => Ok(value),
        None => error("#VALUE!"),
    }
}

/// DMAX(database, field, criteria) - largest selected number, 0 for none
fn fn_dmax(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let numbers = numbers("DMAX", args, ctx)?;
    let largest = numbers.into_iter().reduce(f64::max);
    Ok(CellValue::Number(largest.unwrap_or(0.0)))
}

/// DMIN(database, field, criteria) - smallest selected number, 0 for none
fn fn_dmin(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let numbers = numbers("DMIN", args, ctx)?;
    let smallest = numbers.into_iter().reduce(f64::min);
    Ok(CellValue::Number(smallest.unwrap_or(0.0)))
}

/// DPRODUCT(database, field, criteria) - product of the selected numbers, 0
/// for none
fn fn_dproduct(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let numbers = numbers("DPRODUCT", args, ctx)?;
    let product = numbers
        .into_iter()
        .reduce(|product, number| product * number);
    Ok(finite_number(product.unwrap_or(0.0)))
}

/// DSUM(database, field, criteria) - sum of the selected numbers
fn fn_dsum(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    Ok(finite_number(
        numbers("DSUM", args, ctx)?
            .iter()
            .fold(0.0, |sum, number| sum + number),
    ))
}

/// The variance of the selected numbers of `args`, of a sample or a population.
/// #DIV/0! for too few numbers.
fn variance(name: &str, args: &[Expr], ctx: &mut Evaluator, is_sample: bool) -> Result<f64> {
    stat_basic::variance(&numbers(name, args, ctx)?.into(), is_sample)
        .ok_or_else(|| Error::FormulaError("#DIV/0!".to_string()))
}

/// DSTDEV(database, field, criteria) - standard deviation of a sample
fn fn_dstdev(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    Ok(finite_number(variance("DSTDEV", args, ctx, true)?.sqrt()))
}

/// DSTDEVP(database, field, criteria) - standard deviation of a population
fn fn_dstdevp(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    Ok(finite_number(variance("DSTDEVP", args, ctx, false)?.sqrt()))
}

/// DVAR(database, field, criteria) - variance of a sample
fn fn_dvar(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    Ok(finite_number(variance("DVAR", args, ctx, true)?))
}

/// DVARP(database, field, criteria) - variance of a population
fn fn_dvarp(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    Ok(finite_number(variance("DVARP", args, ctx, false)?))
}
