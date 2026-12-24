//! INDIRECT and OFFSET, which give references that depend on values, and the functions
//! that a file holds for the operators `@` and `#`.

use crate::cell::CellValue;
use crate::error::{Error, Result};
use crate::formula::ast::{Expr, ReleaseOnDrop, TableReference, TableRows};
use crate::formula::eval::{
    coerce_to_bool, coerce_to_string, folded, range_allocation_error, range_area, spans_sheets,
    CellArea, CellFormulaKind, Evaluator, ParsedFormulas,
};
use crate::formula::functions::conversion::checked_trunc_i64;
use crate::formula::functions::table::{gives_array, Builtin, Parameter, Unions};
use crate::formula::functions::{check_arg_count, resolve_function, strip_function_prefix};
use crate::formula::parser::parse_formula_with_budget;
use crate::formula::value::{
    result_shape, Mode, Operand, Reference, ReferenceArea, Value as FormulaValue,
};
use crate::sheet::sheet_names_equal;
use crate::utils::cell_ref::{is_unquoted_sheet_name_char, reference_column, reference_row};
use crate::utils::constants::{MAX_COLUMNS, MAX_ROWS};

/// The function `name` of this family, given in uppercase and without a
/// prefix.
pub(super) fn lookup(name: &str) -> Option<Builtin> {
    use Parameter::Value;
    Some(match name {
        "ANCHORARRAY" => gives_array(anchorarray_value, &[Parameter::Reference], &[])
            .lazy(anchorarray_value)
            .unions(Unions::Areas),
        "INDIRECT" => gives_array(indirect_value, &[Value, Value], &[]).lazy(indirect_value),
        "OFFSET" => gives_array(
            offset_value,
            &[Parameter::Reference, Value, Value, Value, Value],
            &[],
        )
        .lazy(offset_value),
        "SINGLE" => gives_array(single_value, &[Parameter::Whole], &[]).lazy(single_value),
        _ => return None,
    })
}

fn failure(code: &str) -> Error {
    Error::FormulaError(code.to_string())
}

/// SINGLE(value), which `@value` is in a file: the cell of a reference in the row or
/// column of the formula, as a reference, or the first element of an array.
fn single_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<FormulaValue> {
    check_arg_count("SINGLE", args, 1, 1)?;
    let reference = match ctx.eval_value(&args[0], mode.of_several())? {
        FormulaValue::Reference(reference) => reference,
        FormulaValue::Array(array) => return Ok(FormulaValue::Scalar(array.into_first())),
        value => return Ok(value),
    };
    if reference.spans_sheets() {
        return Err(failure("#REF!"));
    }
    let ReferenceArea { sheet, area } = reference
        .only_area()
        .cloned()
        .ok_or_else(|| failure("#VALUE!"))?;
    let offset = match area.len() {
        1 => 0,
        _ => ctx
            .intersected_offset(area)
            .ok_or_else(|| failure("#VALUE!"))?,
    };
    let col = area.min_col + (offset % area.width()) as u32;
    let row = area.min_row + (offset / area.width()) as u32;
    let cell = CellArea {
        min_col: col,
        min_row: row,
        max_col: col,
        max_row: row,
    };
    Ok(FormulaValue::Reference(Reference::single(sheet, cell)))
}

/// ANCHORARRAY(cell), which `cell#` is in a file: the cells that the formula in `cell`
/// fills, or #REF! when it holds none.
fn anchorarray_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<FormulaValue> {
    check_arg_count("ANCHORARRAY", args, 1, 1)?;
    let reference = match ctx.eval_value(&args[0], mode.of_operand())? {
        FormulaValue::Reference(reference) => reference,
        FormulaValue::Scalar(CellValue::Error(code)) => return Err(failure(&code)),
        _ => return Err(failure("#REF!")),
    };
    let cell = reference.only_area().ok_or_else(|| failure("#REF!"))?;
    let ReferenceArea { sheet, area } = filled_cells(cell, ctx)?;
    Ok(FormulaValue::Reference(Reference::single(sheet, area)))
}

/// The cells that the formula in `cell` fills, after its calculation, or #REF! when
/// `cell` is not the one cell with a formula.
fn filled_cells(cell: &ReferenceArea, ctx: &mut Evaluator) -> Result<ReferenceArea> {
    if cell.area.len() != 1 {
        return Err(failure("#REF!"));
    }
    let Some(workbook) = ctx.workbook() else {
        return Err(ctx.cannot_calculate("the cells that a formula fills"));
    };
    ctx.read_cell(cell, 0)?;
    let (col, row) = (cell.area.min_col, cell.area.min_row);
    let sheet = cell.sheet.as_deref().unwrap_or(ctx.current_sheet());
    let area = workbook.spill_area(sheet, col, row)?;
    Ok(ReferenceArea {
        sheet: cell.sheet.clone(),
        area: area.ok_or_else(|| failure("#REF!"))?,
    })
}

/// What INDIRECT or OFFSET gives.
pub(crate) enum Referred {
    /// A reference or an error value.
    One(FormulaValue),
    /// One reference for each element of the arrays among the arguments.
    Several(ReferenceArray),
}

/// An array of references. Some functions read each of them on its own; see
/// [`spreads_references`](crate::formula::functions::spreads_references).
pub(crate) struct ReferenceArray {
    /// For each element its position in `areas`, or an error value.
    pub(crate) elements: Operand,
    pub(crate) areas: Vec<ReferenceArea>,
}

/// The most references of one array.
const MAX_ARRAY_REFERENCES: usize = 1 << 18;

/// What `call`, a call of INDIRECT or OFFSET, gives in `mode`, or `None` for any
/// other expression.
pub(crate) fn referred(call: &Expr, ctx: &mut Evaluator, mode: Mode) -> Result<Option<Referred>> {
    let Expr::Function { name, args } = call else {
        return Ok(None);
    };
    match strip_function_prefix(name) {
        "INDIRECT" => indirect(args, ctx, mode).map(Some),
        "OFFSET" => offset(args, ctx, mode).map(Some),
        _ => Ok(None),
    }
}

/// `referred` where only one reference can be used. The formula keeps its stored
/// result otherwise.
fn one_reference(referred: Referred, ctx: &Evaluator) -> Result<FormulaValue> {
    match referred {
        Referred::One(value) => Ok(value),
        Referred::Several(_) => Err(ctx.cannot_calculate("an array of references")),
    }
}

fn indirect_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<FormulaValue> {
    let referred = indirect(args, ctx, mode)?;
    one_reference(referred, ctx)
}

fn offset_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<FormulaValue> {
    let referred = offset(args, ctx, mode)?;
    one_reference(referred, ctx)
}

/// Whether Excel takes the one value of `arg` for an array of one element, because
/// it comes from ROW or COLUMN and arrays are calculated in `mode`.
fn is_line_array(arg: &Expr, mode: Mode) -> bool {
    if mode.intersects() {
        return false;
    }
    let mut stack = vec![arg];
    while let Some(expr) = stack.pop() {
        match expr {
            Expr::Function { name, args } => {
                if matches!(strip_function_prefix(name), "COLUMN" | "ROW") {
                    return true;
                }
                // SUM and other functions that read all elements give one value.
                let builtin = resolve_function(name);
                let takes_whole = |index: usize| {
                    builtin.is_some_and(|builtin| builtin.parameters.get(index).takes_whole())
                };
                for (index, arg) in args.iter().enumerate() {
                    if !takes_whole(index) {
                        stack.push(arg);
                    }
                }
            }
            Expr::BinaryOp { left, right, .. } => stack.extend([&**left, &**right]),
            Expr::UnaryOp { operand, .. } | Expr::Paren(operand) | Expr::NameValue(operand) => {
                stack.push(operand);
            }
            _ => {}
        }
    }
    false
}

/// Calls `area` with the values of `operands`: once, or for each element of the
/// arrays when there are any or `is_array` tells that there would be in Excel.
fn for_elements(
    operands: &[Operand],
    is_array: bool,
    ctx: &mut Evaluator,
    area: impl Fn(&[&CellValue], &mut Evaluator) -> Result<ReferenceArea>,
) -> Result<Referred> {
    let elements_at = |row: usize, column: usize| -> Result<Vec<&CellValue>> {
        let elements = operands.iter().map(|operand| operand.get(row, column));
        let elements: Option<Vec<&CellValue>> = elements.collect();
        elements.ok_or_else(|| failure("#N/A"))
    };
    let mut kinds = operands.iter();
    if !is_array && kinds.all(|operand| matches!(operand, Operand::Scalar(_))) {
        let ReferenceArea { sheet, area } = area(&elements_at(0, 0)?, ctx)?;
        let reference = Reference::single(sheet, area);
        return Ok(Referred::One(FormulaValue::Reference(reference)));
    }
    let (_, rows, columns) = result_shape(operands);
    let count = rows.saturating_mul(columns);
    if count > MAX_ARRAY_REFERENCES {
        return Err(ctx.cannot_calculate("an array of so many references"));
    }
    let bytes = count.saturating_mul(std::mem::size_of::<ReferenceArea>());
    ctx.budget.charge_formula_read_bytes(bytes as u64)?;
    ctx.charge_evaluation_work(count as u64)?;
    let mut areas: Vec<ReferenceArea> = Vec::new();
    areas
        .try_reserve_exact(count)
        .map_err(|_| range_allocation_error())?;
    let elements = ctx.fill_array(operands, |ctx, row, column| {
        let found = area(&elements_at(row, column)?, ctx)?;
        let index = areas.len();
        areas.push(found);
        Ok(CellValue::Number(index as f64))
    })?;
    let elements = ctx.settle(elements, Mode::Cells)?;
    Ok(Referred::Several(ReferenceArray { elements, areas }))
}

/// `value`, or the error that it is.
fn no_error(value: &CellValue) -> Result<&CellValue> {
    match value {
        CellValue::Error(code) => Err(failure(code)),
        value => Ok(value),
    }
}

/// The mode of the numbers of OFFSET and the text of INDIRECT. Directly in an argument
/// such as that of SUM they are one value.
fn number_mode(mode: Mode) -> Mode {
    match mode {
        Mode::Passed => Mode::Cell,
        mode => mode,
    }
}

/// OFFSET(reference, rows, cols, \[height\], \[width\]) - returns the cells of the
/// size `height` by `width` that lie `rows` and `cols` away from the first cell of
/// `reference`, or #REF! when they are not all on the sheet. An omitted size is that
/// of `reference`, and a negative one counts up or to the left.
fn offset(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Referred> {
    check_arg_count("OFFSET", args, 3, 5)?;
    let base = match ctx.eval_references(&args[0], mode)? {
        Some(referred) => referred,
        None => Referred::One(ctx.eval_value(&args[0], mode)?),
    };
    let (first, bases) = match base {
        Referred::Several(array) => (array.elements, array.areas),
        Referred::One(FormulaValue::Reference(reference)) => {
            let bases = reference.only_area().cloned().into_iter().collect();
            (Operand::Scalar(CellValue::Number(0.0)), bases)
        }
        Referred::One(FormulaValue::Scalar(CellValue::Error(code))) => return Err(failure(&code)),
        Referred::One(_) => return Err(failure("#VALUE!")),
    };
    let mut is_array = false;
    let mut operands = vec![first];
    let mode = number_mode(mode);
    // The operand of each number, or none for an omitted size.
    let mut places = [None; 4];
    for (index, (place, arg)) in places.iter_mut().zip(&args[1..]).enumerate() {
        if index >= 2 && matches!(arg, Expr::Missing) {
            continue;
        }
        is_array |= is_line_array(arg, mode);
        *place = Some(operands.len());
        operands.push(ctx.eval_operand(arg, mode)?);
    }
    for_elements(&operands, is_array, ctx, |values, ctx| {
        let base = match no_error(values[0])? {
            CellValue::Number(index) => bases.get(*index as usize),
            _ => None,
        };
        let mut numbers = [None; 4];
        for (number, place) in numbers.iter_mut().zip(places) {
            if let Some(value) = place.and_then(|place| values.get(place)) {
                *number = Some(ctx.number(no_error(value)?)?);
            }
        }
        let ReferenceArea { sheet, area } = base.ok_or_else(|| failure("#VALUE!"))?;
        let [rows, cols, height, width] = numbers;
        let rows = moved_lines(area.min_row, area.max_row, rows, height, MAX_ROWS);
        let cols = moved_lines(area.min_col, area.max_col, cols, width, MAX_COLUMNS);
        let (Some((min_row, max_row)), Some((min_col, max_col))) = (rows, cols) else {
            return Err(failure("#REF!"));
        };
        Ok(ReferenceArea {
            sheet: sheet.clone(),
            area: CellArea {
                min_col,
                min_row,
                max_col,
                max_row,
            },
        })
    })
}

/// The first and last of the rows or columns that OFFSET gives for those from `first`
/// to `last`, or `None` when there are none or one is not from 1 to `limit`.
///
/// The numbers are cut to integers. For a size between -1 and 1 that is not 0 Excel
/// gives two lines: the first one and the one before it, or after it when the size is
/// negative.
pub(crate) fn moved_lines(
    first: u32,
    last: u32,
    distance: Option<f64>,
    size: Option<f64>,
    limit: u32,
) -> Option<(u32, u32)> {
    let limit = i64::from(limit);
    let first_moved = i64::from(first) + checked_trunc_i64(distance.unwrap_or(0.0), -limit, limit)?;
    let last_moved = match size {
        None => first_moved + i64::from(last) - i64::from(first),
        Some(0.0) => return None,
        Some(size) => {
            let count = checked_trunc_i64(size, -limit, limit)?;
            first_moved + if size < 0.0 { count + 1 } else { count - 1 }
        }
    };
    let (start, end) = (first_moved.min(last_moved), first_moved.max(last_moved));
    if start < 1 || end > limit {
        return None;
    }
    Some((u32::try_from(start).ok()?, u32::try_from(end).ok()?))
}

/// INDIRECT(text, \[a1\]) - returns the reference that `text` names in the notation
/// A1, or R1C1 when `a1` is FALSE; #REF! when it names none.
///
/// The text is one cell, one range, a defined name whose whole formula is one of
/// these, the name of a table for its data, or a structured reference. The formula
/// keeps its stored result for a reference to another workbook.
fn indirect(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Referred> {
    check_arg_count("INDIRECT", args, 1, 2)?;
    let mode = number_mode(mode);
    let mut is_array = false;
    let mut operands = Vec::with_capacity(args.len());
    for arg in args {
        is_array |= is_line_array(arg, mode);
        operands.push(ctx.eval_operand(arg, mode)?);
    }
    for_elements(&operands, is_array, ctx, |values, ctx| {
        let text = no_error(values[0])?;
        let is_a1 = match values.get(1) {
            Some(value) => coerce_to_bool(no_error(value)?)?,
            None => true,
        };
        named_area(&coerce_to_string(text), is_a1, ctx)
    })
}

/// Whether `c` may stand between the parts of a reference.
fn is_space(c: char) -> bool {
    matches!(c, ' ' | '\n')
}

/// The area that `text` names, for [`indirect`]: with `#` at the end the cells that the
/// dynamic array in the named cell fills.
fn named_area(text: &str, is_a1: bool, ctx: &mut Evaluator) -> Result<ReferenceArea> {
    ctx.charge_evaluation_work(text.len() as u64)?;
    if text.starts_with(is_space) {
        return Err(failure("#REF!"));
    }
    let text = text.trim_end_matches(is_space);
    if let Some(cell) = text.strip_suffix('#') {
        if cell.contains(':') {
            return Err(failure("#REF!"));
        }
        let cell = plain_area(cell.trim_end_matches(is_space), is_a1, ctx)?;
        return dynamic_area(&cell, ctx);
    }
    plain_area(text, is_a1, ctx)
}

/// The cells that the dynamic array in `cell` fills. Unlike the operator `#`, INDIRECT
/// takes no other formula.
fn dynamic_area(cell: &ReferenceArea, ctx: &mut Evaluator) -> Result<ReferenceArea> {
    let (col, row) = (cell.area.min_col, cell.area.min_row);
    let sheet = cell.sheet.as_deref().unwrap_or(ctx.current_sheet());
    let formula = match ctx.workbook() {
        Some(workbook) if cell.area.len() == 1 => workbook.cell_formula(sheet, col, row)?,
        _ => None,
    };
    match formula {
        Some(formula) if formula.kind == CellFormulaKind::Dynamic => filled_cells(cell, ctx),
        _ => Err(failure("#REF!")),
    }
}

/// The area that `text` names, which does not end with `#`.
fn plain_area(text: &str, is_a1: bool, ctx: &mut Evaluator) -> Result<ReferenceArea> {
    let Some((sheet, cells)) = split_sheet(text, ctx)? else {
        return Err(failure("#REF!"));
    };
    let sheet = match sheet {
        Some(sheet) => Some(existing_sheet(&sheet, ctx)?),
        None => None,
    };
    let (first, last) = match cells.split_once(':') {
        Some((first, last)) => (first, Some(last)),
        None => (cells, None),
    };
    let area = if is_a1 {
        a1_area(first, last)
    } else {
        r1c1_area(first, last, ctx.position())
    };
    match area {
        Some(area) => Ok(ReferenceArea { sheet, area }),
        None => named_reference(sheet, cells, ctx),
    }
}

/// Splits `text` into the name of a sheet, without its quotes, and what follows
/// the exclamation mark. `None` when what precedes the mark is no name of a sheet.
fn split_sheet<'t>(text: &'t str, ctx: &Evaluator) -> Result<Option<(Option<String>, &'t str)>> {
    let other_workbook = || ctx.cannot_calculate("a reference to another workbook");
    let Some(mut rest) = text.strip_prefix('\'') else {
        let Some((sheet, cells)) = text.split_once('!') else {
            return Ok(Some((None, text)));
        };
        if sheet.starts_with('[') && !sheet.starts_with("[0]") {
            return Err(other_workbook());
        }
        let is_name = !sheet.is_empty() && sheet.chars().all(is_unquoted_sheet_name_char);
        // An exclamation mark may also belong to the name of a column.
        return Ok(match sheet.contains('[') && !sheet.starts_with('[') {
            true => Some((None, text)),
            false => is_name.then(|| (Some(sheet.to_string()), cells.trim_start_matches(is_space))),
        });
    };
    let mut sheet = String::new();
    loop {
        let Some((part, after)) = rest.split_once('\'') else {
            return Ok(None);
        };
        sheet.push_str(part);
        if let Some(after) = after.strip_prefix('\'') {
            sheet.push('\'');
            rest = after;
            continue;
        }
        if sheet.contains(['[', ']']) {
            return Err(other_workbook());
        }
        let cells = after.strip_prefix('!').filter(|_| !sheet.is_empty());
        return Ok(cells.map(|cells| (Some(sheet), cells.trim_start_matches(is_space))));
    }
}

/// The name of the sheet that `name` stands for, as the workbook spells it. Names
/// that differ in the width of their characters are equal, as in Excel.
fn existing_sheet(name: &str, ctx: &Evaluator) -> Result<String> {
    if name == ctx.current_sheet() {
        return Ok(name.to_string());
    }
    let Some(workbook) = ctx.workbook() else {
        return Ok(name.to_string());
    };
    let names = workbook.sheet_names();
    ctx.charge_evaluation_work(names.len() as u64)?;
    let place = |test: &dyn Fn(&str) -> bool| names.iter().position(|other| test(other));
    let index = place(&|other| other == name)
        .or_else(|| place(&|other| sheet_names_equal(other, name)))
        .or_else(|| place(&|other| folded(other).eq(folded(name))));
    index
        .and_then(|index| names.into_iter().nth(index))
        .ok_or_else(|| failure("#REF!"))
}

/// The column and the row that one end of a reference names.
type Corner = (Option<u32>, Option<u32>);

/// The cells from `first` to `last` in the notation A1: two cells, or two columns or
/// rows in a range. Spaces around the colon are possible between cells.
fn a1_area(first: &str, last: Option<&str>) -> Option<CellArea> {
    let start = a1_corner(first.trim_end_matches(is_space))?;
    let is_cell = start.0.is_some() && start.1.is_some();
    let Some(last) = last else {
        return is_cell.then(|| area_between(start, start)).flatten();
    };
    if !is_cell && (first.ends_with(is_space) || last.starts_with(is_space)) {
        return None;
    }
    area_between(start, a1_corner(last.trim_start_matches(is_space))?)
}

/// The column and the row in `text`, such as `$B$2`, `B`, or `2`.
fn a1_corner(text: &str) -> Option<Corner> {
    let after_mark = text.strip_prefix('$').unwrap_or(text);
    let digits = after_mark.trim_start_matches(|c: char| c.is_ascii_alphabetic());
    let letters = &after_mark[..after_mark.len() - digits.len()];
    if letters.is_empty() {
        return Some((None, Some(a1_row(digits)?)));
    }
    let col = reference_column(letters)?;
    if digits.is_empty() {
        return Some((Some(col), None));
    }
    let row = a1_row(digits.strip_prefix('$').unwrap_or(digits))?;
    Some((Some(col), Some(row)))
}

fn a1_row(digits: &str) -> Option<u32> {
    let is_number = digits.bytes().all(|byte| byte.is_ascii_digit());
    is_number.then(|| reference_row(digits)).flatten()
}

/// The cells between two corners that both name a cell, a column, or a row.
fn area_between(first: Corner, last: Corner) -> Option<CellArea> {
    let lines = |first: Option<u32>, last: Option<u32>, limit: u32| match (first, last) {
        (Some(first), Some(last)) => Some((first.min(last), first.max(last))),
        (None, None) => Some((1, limit)),
        _ => None,
    };
    let (min_col, max_col) = lines(first.0, last.0, MAX_COLUMNS)?;
    let (min_row, max_row) = lines(first.1, last.1, MAX_ROWS)?;
    Some(CellArea {
        min_col,
        min_row,
        max_col,
        max_row,
    })
}

/// The cells from `first` to `last` in the notation R1C1 for a formula at
/// `position`, a column and a row. A column right after a cell and a colon is in the
/// row of the cell.
fn r1c1_area(first: &str, last: Option<&str>, position: (u32, u32)) -> Option<CellArea> {
    let start = r1c1_corner(first.trim_end_matches(is_space), position)?;
    let Some(last) = last else {
        return area_between(start, start);
    };
    let is_close = !first.ends_with(is_space) && !last.starts_with(is_space);
    let end = r1c1_corner(last.trim_start_matches(is_space), position)?;
    let end = match (start, end) {
        ((Some(_), row), (col, None)) if is_close => (col, row),
        _ => end,
    };
    area_between(start, end)
}

/// The column and the row in `text`, such as `R1C1`, `R[-1]C`, `R2`, or `C`.
fn r1c1_corner(text: &str, (col, row): (u32, u32)) -> Option<Corner> {
    let (row, rest) = r1c1_line(text, 'R', row, MAX_ROWS)?;
    let (col, rest) = r1c1_line(rest, 'C', col, MAX_COLUMNS)?;
    (rest.is_empty() && (row.is_some() || col.is_some())).then_some((col, row))
}

/// Reads the row or column at the start of `text`, which begins with `letter` in
/// either case, and returns it with the text after it. There is none when `text`
/// begins with something else. A distance in brackets counts from `position` and goes
/// on at the other end of the sheet.
fn r1c1_line(text: &str, letter: char, position: u32, limit: u32) -> Option<(Option<u32>, &str)> {
    let mut chars = text.chars();
    if !chars
        .next()
        .is_some_and(|c| c.eq_ignore_ascii_case(&letter))
    {
        return Some((None, text));
    }
    let text = chars.as_str();
    if let Some(inner) = text.strip_prefix('[') {
        let (distance, rest) = inner.split_once(']')?;
        let distance = r1c1_distance(distance, i64::from(limit))?;
        let line = (i64::from(position) - 1 + distance).rem_euclid(i64::from(limit)) + 1;
        return Some((Some(u32::try_from(line).ok()?), rest));
    }
    let rest = text.trim_start_matches(|c: char| c.is_ascii_digit());
    let digits = &text[..text.len() - rest.len()];
    if digits.is_empty() {
        return Some((Some(position), rest));
    }
    let line = digits.parse::<u32>().ok()?;
    (1..=limit).contains(&line).then_some((Some(line), rest))
}

/// The number between brackets, 0 without digits, when it is less than `limit` away
/// from 0.
fn r1c1_distance(text: &str, limit: i64) -> Option<i64> {
    let digits = text.strip_prefix(['-', '+']).unwrap_or(text);
    if digits.is_empty() {
        return Some(0);
    }
    if !digits.bytes().all(|byte| byte.is_ascii_digit()) {
        return None;
    }
    let distance = text.parse::<i64>().ok()?;
    (distance.checked_abs()? < limit).then_some(distance)
}

/// The cells that `cells` stands for as a defined name, the name of a table, or a
/// structured reference; `sheet` is the sheet written before it.
fn named_reference(
    sheet: Option<String>,
    cells: &str,
    ctx: &mut Evaluator,
) -> Result<ReferenceArea> {
    let is_name_char = |c: char| is_unquoted_sheet_name_char(c) || matches!(c, '\\' | '?');
    let after_name = cells.trim_start_matches(is_name_char);
    if !cells.starts_with(|c: char| c.is_alphabetic() || matches!(c, '_' | '\\')) {
        return Err(failure("#REF!"));
    }
    if after_name.is_empty() {
        let name = match sheet {
            Some(sheet) => format!("'{}'!{cells}", sheet.replace('\'', "''")),
            None => cells.to_string(),
        };
        if let Some(definition) = workbook(ctx)?.cells_of_name(&name, ctx.current_sheet())? {
            return area_of(&definition).ok_or_else(|| failure("#REF!"));
        }
        if let Some(cell) = anchor_of_name(name, ctx)? {
            return filled_cells(&cell, ctx);
        }
        let table = Expr::TableRef(Box::new(TableReference {
            table: Some(cells.to_string()),
            rows: TableRows::Data,
            columns: None,
        }));
        return resolved(table, ctx)?.ok_or_else(|| failure("#REF!"));
    }
    // Excel allows no space after the first bracket, unlike the parser.
    let inner = after_name.strip_prefix('[').unwrap_or("");
    if inner.is_empty() || inner.starts_with(is_space) {
        return Err(failure("#REF!"));
    }
    let mut parsed = match parse_formula_with_budget(cells, &ctx.budget) {
        Ok(parsed) => ReleaseOnDrop(parsed),
        Err(error @ Error::ResourceLimitExceeded(_)) => return Err(error),
        Err(_) => return Err(failure("#REF!")),
    };
    if !matches!(&*parsed, Expr::TableRef(_)) {
        return Err(failure("#REF!"));
    }
    let table = std::mem::replace(&mut *parsed, Expr::Missing);
    resolved(table, ctx)?.ok_or_else(|| failure("#REF!"))
}

/// The cell before the `#` when the whole formula of the defined name `name` is such a
/// reference.
fn anchor_of_name(name: String, ctx: &Evaluator) -> Result<Option<ReferenceArea>> {
    let mut expr = ReleaseOnDrop(Expr::Name(name));
    let (col, row) = ctx.position();
    workbook(ctx)?.resolve_names(&mut expr, ctx.current_sheet(), col, row)?;
    let Expr::NameValue(formula) = &*expr else {
        return Ok(None);
    };
    Ok(match &**formula {
        Expr::Function { name, args } if strip_function_prefix(name) == "ANCHORARRAY" => {
            args.first().and_then(area_of)
        }
        _ => None,
    })
}

/// The workbook of the formula, whose names INDIRECT needs.
fn workbook<'a>(ctx: &Evaluator<'a>) -> Result<&'a dyn ParsedFormulas> {
    ctx.workbook()
        .ok_or_else(|| ctx.cannot_calculate("the names of a workbook"))
}

/// The cells that the structured reference `expr` stands for, or `None` when the
/// workbook does not have them.
fn resolved(expr: Expr, ctx: &Evaluator) -> Result<Option<ReferenceArea>> {
    let mut expr = ReleaseOnDrop(expr);
    let (col, row) = ctx.position();
    workbook(ctx)?.resolve_names(&mut expr, ctx.current_sheet(), col, row)?;
    Ok(area_of(&expr))
}

/// The area that `expr` names when it is one cell or range on one sheet.
fn area_of(expr: &Expr) -> Option<ReferenceArea> {
    let (start, end) = match expr {
        Expr::CellRef(cell) => (cell, cell),
        Expr::Range { start, end } => (start, end),
        _ => return None,
    };
    if spans_sheets(start, end) {
        return None;
    }
    range_area(start, end).map(|area| ReferenceArea {
        sheet: start.sheet.clone(),
        area,
    })
}
