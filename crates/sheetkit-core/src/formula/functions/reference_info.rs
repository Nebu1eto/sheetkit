//! Functions about cells, formulas, and sheets: CELL, FORMULATEXT, SHEET, and others.

use crate::cell::CellValue;
use crate::error::{Error, Result};
use crate::formula::ast::{Expr, ReferenceOperator};
use crate::formula::eval::{
    blank_as_zero, coerce_to_string, CellFormulaKind, CellFormulaText, ErrorArguments, Evaluator,
};
use crate::formula::functions::table::{gives_array, takes, Builtin, Parameter, Unions};
use crate::formula::functions::{
    builtin, check_arg_count, error_value, finished_text, is_text, strip_function_prefix, utf16,
};
use crate::formula::stored_names::function_prefix;
use crate::formula::value::{Mode, Operand, Reference, ReferenceArea, Value as FormulaValue};
use crate::sheet::{needs_quotes_in_formula, sheet_names_equal};
use crate::utils::cell_ref::{column_name_to_number, column_number_to_name};
use crate::utils::constants::{MAX_COLUMNS, MAX_ROWS};

/// The function `name` of this family, given in uppercase and without a
/// prefix.
pub(super) fn lookup(name: &str) -> Option<Builtin> {
    use ErrorArguments::Receive;
    use Parameter::{Cells, Element, Position, Selector, Value};

    const REFERENCE: &[Parameter] = &[Parameter::Reference];
    Some(match name {
        "AREAS" => gives_array(areas_value, &[Position], &[]).unions(Unions::Areas),
        "CELL" => {
            gives_array(cell_value, &[Element, Parameter::Reference], &[]).unions(Unions::Areas)
        }
        "FORMULATEXT" => gives_array(formulatext_value, REFERENCE, &[]).unions(Unions::Areas),
        "HYPERLINK" => takes(fn_hyperlink, &[Element, Selector]).lazy(hyperlink_value),
        "ISFORMULA" => gives_array(isformula_value, REFERENCE, &[]).unions(Unions::Areas),
        "ISNONTEXT" => takes(fn_isnontext, &[Value]).errors(Receive),
        "ISREF" => gives_array(isref_value, &[Cells], &[])
            .unions(Unions::Areas)
            .errors(Receive),
        "SHEET" => gives_array(sheet_value, &[Cells], &[]).unions(Unions::Areas),
        "SHEETS" => gives_array(sheets_value, &[Position], &[]).unions(Unions::Areas),
        _ => return None,
    })
}

fn failure(code: &str) -> Error {
    Error::FormulaError(code.to_string())
}

fn number(value: usize) -> FormulaValue {
    FormulaValue::Scalar(CellValue::Number(value as f64))
}

/// The reference that an evaluated argument holds, or the error in its place.
fn reference(arg: &Expr) -> Result<Reference> {
    Reference::of_argument(arg).ok_or_else(|| failure(arg.error_code().unwrap_or("#VALUE!")))
}

/// AREAS(reference) - returns the number of areas in a reference.
fn areas_value(args: &[Expr], _: &mut Evaluator, _: Mode) -> Result<FormulaValue> {
    check_arg_count("AREAS", args, 1, 1)?;
    Ok(number(reference(&args[0])?.areas().len()))
}

/// ISREF(value) - whether the argument is a reference.
fn isref_value(args: &[Expr], _: &mut Evaluator, _: Mode) -> Result<FormulaValue> {
    check_arg_count("ISREF", args, 1, 1)?;
    let is_reference = Reference::of_argument(&args[0]).is_some();
    Ok(FormulaValue::Scalar(CellValue::Bool(is_reference)))
}

/// ISNONTEXT(value) - whether the argument is no text; a blank cell and an error
/// are none.
fn fn_isnontext(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ISNONTEXT", args, 1, 1)?;
    let value = ctx.eval_expr(&args[0])?;
    Ok(CellValue::Bool(!is_text(&value)))
}

/// The most characters of the address of HYPERLINK.
const MAX_LINK_UNITS: usize = 255;

/// HYPERLINK(link, \[name\]) - returns the name, or the address as text without
/// one. A blank or omitted name is 0.
fn fn_hyperlink(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("HYPERLINK", args, 1, 2)?;
    let link = ctx.eval_expr(&args[0])?;
    let name = match args.get(1) {
        Some(name) => Some(ctx.eval_expr(name)?),
        None => None,
    };
    hyperlink(&link, name, ctx)
}

/// The result of HYPERLINK for one address.
fn hyperlink(link: &CellValue, name: Option<CellValue>, ctx: &Evaluator) -> Result<CellValue> {
    if let Some(error) = error_value(link) {
        return Ok(error);
    }
    let link = coerce_to_string(link);
    if utf16::units(&link) > MAX_LINK_UNITS {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    }
    match name {
        None => finished_text(ctx, link),
        Some(name) => Ok(blank_as_zero(name)),
    }
}

/// [`fn_hyperlink`] over arrays. In an array formula an array of names is the result
/// as it is. An array of addresses gives an array only in one that fills several
/// cells, with the first name for all.
fn hyperlink_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<FormulaValue> {
    check_arg_count("HYPERLINK", args, 1, 2)?;
    let links = ctx.eval_operand(&args[0], mode.of_branch())?;
    let names = match args.get(1) {
        Some(name) => Some(ctx.eval_operand(name, mode.of_branch())?),
        None => None,
    };
    if let (Operand::Array(links), Mode::Cells) = (&links, mode) {
        let name = names.map(Operand::into_first);
        let mut array = ctx.new_array(links.rows(), links.rows(), links.columns())?;
        for link in links.iter() {
            array.push(ctx.charge_output(hyperlink(link, name.clone(), ctx)?)?)?;
        }
        return array.finish().map(FormulaValue::Array);
    }
    let link = links.into_first();
    let names = match (names, mode) {
        (Some(Operand::Array(_)), Mode::Argument) => {
            return Err(ctx.cannot_calculate("an array of names of hyperlinks"));
        }
        (Some(Operand::Array(names)), Mode::Formula | Mode::Cells) => names,
        (names, _) => {
            let name = names.map(Operand::into_first);
            return hyperlink(&link, name, ctx).map(FormulaValue::Scalar);
        }
    };
    let first = hyperlink(&link, Some(CellValue::Empty), ctx)?;
    if error_value(&first).is_some() {
        return Ok(FormulaValue::Scalar(first));
    }
    let mut array = ctx.new_array(names.rows(), names.rows(), names.columns())?;
    for name in names.iter() {
        array.push(ctx.charge_output(blank_as_zero(name.clone()))?)?;
    }
    array.finish().map(FormulaValue::Array)
}

/// The names of the sheets, after charging for going through them.
fn sheet_names(ctx: &Evaluator) -> Result<Vec<String>> {
    let Some(workbook) = ctx.workbook() else {
        return Err(ctx.cannot_calculate("the sheets of a workbook"));
    };
    let names = workbook.sheet_names();
    ctx.charge_evaluation_work(names.len() as u64)?;
    Ok(names)
}

/// The number of the sheet `name`, counted from 1, or #N/A.
fn sheet_number(name: &str, ctx: &Evaluator) -> Result<FormulaValue> {
    let names = sheet_names(ctx)?;
    let index = names.iter().position(|other| other == name);
    let index = index.or_else(|| {
        let mut names = names.iter();
        names.position(|other| sheet_names_equal(other, name))
    });
    index
        .map(|index| number(index + 1))
        .ok_or_else(|| failure("#N/A"))
}

/// SHEET(\[value\]) - returns the number of the sheet of a reference, of the sheet
/// with a name, or of the formula. An array is #N/A as a whole.
fn sheet_value(args: &[Expr], ctx: &mut Evaluator, _: Mode) -> Result<FormulaValue> {
    check_arg_count("SHEET", args, 0, 1)?;
    let Some(arg) = args.first() else {
        return sheet_number(ctx.current_sheet(), ctx);
    };
    if let Some(reference) = Reference::of_argument(arg) {
        let sheet = reference
            .areas()
            .first()
            .and_then(|area| area.sheet.as_deref());
        return sheet_number(sheet.unwrap_or(ctx.current_sheet()), ctx);
    }
    match arg {
        Expr::String(name) => sheet_number(name, ctx),
        arg => Err(failure(arg.error_code().unwrap_or("#N/A"))),
    }
}

/// SHEETS(\[reference\]) - returns the number of sheets in a reference, which is 1,
/// or in the workbook.
fn sheets_value(args: &[Expr], ctx: &mut Evaluator, _: Mode) -> Result<FormulaValue> {
    check_arg_count("SHEETS", args, 0, 1)?;
    match args.first() {
        None => Ok(number(sheet_names(ctx)?.len())),
        Some(arg) => reference(arg).map(|_| number(1)),
    }
}

/// CELL(type, \[reference\]) - returns the column, row, address, contents, or kind
/// of contents of the first cell of a reference.
///
/// The formula keeps its stored result for every other type, which depends on
/// formats or the file or has a name in another language, without a reference, for
/// which Excel uses the cell that was changed last, and for the address of a cell on
/// another sheet, which begins with the name of the file.
fn cell_value(args: &[Expr], ctx: &mut Evaluator, _: Mode) -> Result<FormulaValue> {
    check_arg_count("CELL", args, 1, 2)?;
    if let Some(code) = args[0].error_code() {
        return Err(failure(code));
    }
    let kind = match &args[0] {
        Expr::String(kind) => kind.to_ascii_lowercase(),
        _ => String::new(),
    };
    let is_known = matches!(
        kind.as_str(),
        "address" | "col" | "contents" | "row" | "type"
    );
    let arg = args.get(1).filter(|arg| !matches!(arg, Expr::Missing));
    let Some(arg) = arg.filter(|_| is_known) else {
        return Err(ctx.cannot_calculate("this type of CELL"));
    };
    let reference = reference(arg)?;
    let Some(first) = reference.areas().first() else {
        return Err(failure("#VALUE!"));
    };
    Ok(FormulaValue::Scalar(match kind.as_str() {
        "address" => CellValue::String(address(&reference, ctx)?),
        "col" => CellValue::Number(f64::from(first.area.min_col)),
        "row" => CellValue::Number(f64::from(first.area.min_row)),
        "contents" => ctx.read_cell(first, 0)?,
        _ => {
            let kind = match ctx.read_cell(first, 0)? {
                CellValue::Empty => "b",
                value if is_text(&value) => "l",
                _ => "v",
            };
            CellValue::String(kind.to_string())
        }
    }))
}

/// The absolute addresses of the first cells of all areas of `reference`.
fn address(reference: &Reference, ctx: &Evaluator) -> Result<String> {
    let mut text = String::new();
    for ReferenceArea { sheet, area } in reference.areas() {
        let is_here = |sheet: &str| sheet_names_equal(sheet, ctx.current_sheet());
        if !sheet.as_deref().is_none_or(is_here) {
            return Err(ctx.cannot_calculate("the address of a cell on another sheet"));
        }
        if !text.is_empty() {
            text.push(',');
        }
        let col = column_number_to_name(area.min_col)?;
        text.push_str(&format!("${col}${}", area.min_row));
        ctx.check_output_bytes(text.len() as u64)?;
    }
    Ok(text)
}

/// The result of `function` for the formula of the first cell of a reference, or
/// for those of all cells in its first area where a range is an array.
fn for_formulas(
    arg: &Expr,
    ctx: &mut Evaluator,
    mode: Mode,
    function: impl Fn(Option<CellFormulaText>, Place, &Evaluator) -> Result<CellValue>,
) -> Result<FormulaValue> {
    let reference = reference(arg)?;
    let Some(ReferenceArea { sheet, area }) = reference.areas().first() else {
        return Err(failure("#VALUE!"));
    };
    let Some(workbook) = ctx.workbook() else {
        return Err(ctx.cannot_calculate("the formula of a cell"));
    };
    let sheet = sheet
        .clone()
        .unwrap_or_else(|| ctx.current_sheet().to_string());
    let result = |col, row, ctx: &Evaluator| {
        let sheet = sheet.as_str();
        ctx.charge_evaluation_work(1)?;
        let formula = workbook.cell_formula(sheet, col, row)?;
        function(formula, Place { sheet, col, row }, ctx)
    };
    if mode.intersects() || area.len() == 1 {
        return result(area.min_col, area.min_row, ctx).map(FormulaValue::Scalar);
    }
    let (rows, columns) = (area.height() as usize, area.width() as usize);
    let mut array = ctx.new_array(rows, rows, columns)?;
    let cells = (area.min_row..=area.max_row)
        .flat_map(|row| (area.min_col..=area.max_col).map(move |col| (col, row)));
    for (col, row) in cells {
        array.push(result(col, row, ctx)?)?;
    }
    array.finish().map(FormulaValue::Array)
}

/// ISFORMULA(reference) - whether a cell holds a formula or is filled by an array
/// formula.
fn isformula_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<FormulaValue> {
    check_arg_count("ISFORMULA", args, 1, 1)?;
    for_formulas(&args[0], ctx, mode, |formula, _, _| {
        Ok(CellValue::Bool(formula.is_some()))
    })
}

/// The most characters of a formula that FORMULATEXT returns.
const MAX_FORMULA_UNITS: usize = 8_192;

/// FORMULATEXT(reference) - returns the formula of a cell as Excel shows it, or
/// #N/A for a cell without one.
///
/// The formula with this function keeps its stored result when SheetKit does not know
/// how Excel shows the other one; see [`ShownFormula`].
fn formulatext_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<FormulaValue> {
    check_arg_count("FORMULATEXT", args, 1, 1)?;
    for_formulas(&args[0], ctx, mode, |formula, place, ctx| {
        let not_available = CellValue::Error("#N/A".to_string());
        let Some(formula) = formula else {
            return Ok(not_available);
        };
        let shown = match &formula.text {
            Some(text) => ShownFormula::write(text, formula.kind, place, ctx)?,
            None => None,
        };
        match shown {
            None => Err(ctx.cannot_calculate("the text of this formula")),
            Some(text) if utf16::units(&text) > MAX_FORMULA_UNITS => Ok(not_available),
            Some(text) => finished_text(ctx, text),
        }
    })
}

/// The cell of a formula.
#[derive(Clone, Copy)]
struct Place<'p> {
    sheet: &'p str,
    col: u32,
    row: u32,
}

/// How many values a part of a formula stands for.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Shape {
    Single,
    /// A range, an array, or a call that can give one. Where one value is expected,
    /// Excel shows `@` before it.
    Several,
    /// What a function such as ROW tells about several cells. Excel shows `@` before
    /// it also where a function takes a whole range.
    Lines,
    /// A reference to several areas. Excel shows nothing before it.
    Union,
}

/// An operand whose text is written.
#[derive(Clone, Copy)]
struct ShownOperand {
    shape: Shape,
    /// Where `@` goes in the written text: before the spaces in front.
    start: usize,
    is_reference: bool,
    kind: Kind,
}

/// What an operand is, as far as the functions around it look at that.
#[derive(Debug, Clone, Copy, PartialEq)]
enum Kind {
    Number(f64),
    /// A written range with its numbers of columns and rows.
    Range(u64, u64),
    /// A call of MATCH.
    Match,
    /// Another call.
    Call,
    /// The cells of `#` after a cell, which Excel takes like an array inside an argument.
    Spill,
    Other,
}

/// What two parentheses enclose.
enum Enclosed {
    /// The whole formula, or an expression in parentheses.
    Expression,
    /// The arguments of a function.
    Arguments {
        name: String,
        builtin: Builtin,
        /// The mode of the call.
        mode: Mode,
        parameter: Parameter,
        /// The arguments before the current one.
        arguments: Vec<Option<ShownOperand>>,
        /// Whether one of them makes the function give several values.
        spreads: bool,
    },
    /// The argument of the function that a file holds for `@`.
    Intersected,
    /// The argument of the function that a file holds for `#` after a cell.
    Spilled,
}

/// An expression that is not complete yet.
struct Level {
    enclosed: Enclosed,
    /// Where the operand starts that the parentheses and the name before them are.
    start: usize,
    /// How the operands are calculated.
    mode: Mode,
    /// Whether a function around them takes all values of an array.
    takes_arrays: bool,
    /// The last operand.
    operand: Option<ShownOperand>,
    /// Whether an operand comes next.
    is_open: bool,
    /// Whether an operator other than one between references was read.
    is_calculated: bool,
    /// The operator between references before the next operand.
    joining: Option<ReferenceOperator>,
}

impl Level {
    fn new(enclosed: Enclosed, start: usize, mode: Mode, takes_arrays: bool) -> Self {
        Level {
            enclosed,
            start,
            mode,
            takes_arrays,
            operand: None,
            is_open: true,
            is_calculated: false,
            joining: None,
        }
    }
}

/// Writes the text of a stored formula as Excel shows it.
///
/// Excel rewrites a formula when it loads a file: functions, references, and error
/// values in uppercase, sheet names as the sheets have them, the corners of a range
/// in order, numbers without needless digits, and no space before a comma. It
/// hides the prefixes of newer functions, and in an ordinary formula it shows `@`
/// before everything of which it takes one value out of several.
///
/// Every method gives `None` for text of which Excel's rendering was not measured:
/// calls of functions that SheetKit does not have, LET and LAMBDA, newer functions
/// without their prefix, references to other workbooks and to several sheets, and
/// names that the workbook does not resolve.
struct ShownFormula<'f, 'c, 'e> {
    /// The text that is not written yet.
    rest: &'f str,
    out: String,
    /// The places in `out` where `@` goes.
    marks: Vec<usize>,
    levels: Vec<Level>,
    sheets: Vec<String>,
    place: Place<'f>,
    ctx: &'c Evaluator<'e>,
    /// The failure that ended the writing.
    error: Option<Error>,
}

impl<'f, 'c, 'e> ShownFormula<'f, 'c, 'e> {
    /// The text that Excel shows for the formula `text` of the cell at `place`, or
    /// `None` when that is not known.
    fn write(
        text: &'f str,
        kind: CellFormulaKind,
        place: Place<'f>,
        ctx: &'c Evaluator<'e>,
    ) -> Result<Option<String>> {
        let (mode, before, after) = match kind {
            CellFormulaKind::Ordinary => (Mode::Cell, "=", ""),
            CellFormulaKind::Array => (Mode::Formula, "{=", "}"),
            CellFormulaKind::Dynamic => (Mode::Formula, "=", ""),
        };
        ctx.charge_evaluation_work(text.len() as u64)?;
        let mut writer = ShownFormula {
            rest: text,
            out: String::with_capacity(text.len()),
            marks: Vec::new(),
            levels: vec![Level::new(Enclosed::Expression, 0, mode, false)],
            sheets: if text.contains('!') {
                sheet_names(ctx)?
            } else {
                Vec::new()
            },
            place,
            ctx,
            error: None,
        };
        let is_written = writer.write_all().is_some();
        if let Some(error) = writer.error {
            return Err(error);
        }
        if !is_written {
            return Ok(None);
        }
        let mut marks = writer.marks;
        marks.sort_unstable();
        let mut shown = String::with_capacity(writer.out.len() + marks.len() + 3);
        shown.push_str(before);
        let mut written = 0;
        for mark in marks {
            shown.push_str(writer.out.get(written..mark).unwrap_or_default());
            shown.push('@');
            written = mark;
        }
        shown.push_str(writer.out.get(written..).unwrap_or_default());
        shown.push_str(after);
        Ok(Some(shown))
    }

    fn write_all(&mut self) -> Option<()> {
        while !self.rest.is_empty() {
            self.write_next()?;
        }
        if self.levels.len() != 1 {
            return None;
        }
        let operand = self.end_expression()?;
        self.mark(operand)
    }

    /// Writes the next operand, operator, or separator and the space before it.
    fn write_next(&mut self) -> Option<()> {
        let after = self.rest.trim_start_matches([' ', '\n']);
        let (gap, _) = self.rest.split_at(self.rest.len() - after.len());
        let next = after.chars().next()?;
        self.rest = after;
        let is_open = self.level()?.is_open;
        match next {
            ',' if gap.contains('\n') => None,
            ',' => self.next_argument(),
            ')' => {
                // Excel shows no space before `#`.
                if !matches!(self.level()?.enclosed, Enclosed::Spilled) {
                    self.out.push_str(gap);
                }
                self.close()
            }
            '+' | '-' if is_open => {
                self.out.push_str(gap);
                if self.is_sign_of_number() {
                    return self.take(1).map(drop);
                }
                self.level()?.is_calculated = true;
                self.copy(1)
            }
            '+' | '-' | '*' | '/' | '^' | '&' | '=' | '<' | '>' | '%' | ':' if !is_open => {
                self.out.push_str(gap);
                self.operator(next)
            }
            _ => {
                if !is_open {
                    if gap.is_empty() || gap.contains('\n') {
                        return None;
                    }
                    self.join(ReferenceOperator::Intersection)?;
                }
                let start = self.out.len();
                if start > 0 || self.levels.len() > 1 {
                    self.out.push_str(gap);
                }
                self.operand(next, start)
            }
        }
    }

    fn level(&mut self) -> Option<&mut Level> {
        self.levels.last_mut()
    }

    /// Whether a plus sign and the number right after it come next. Excel reads both as
    /// the number, which it shows without the sign.
    fn is_sign_of_number(&self) -> bool {
        let Some(number) = self.rest.strip_prefix('+') else {
            return false;
        };
        let is_line = || {
            number
                .get(word_len(number)..)
                .is_some_and(|rest| rest.starts_with(':'))
        };
        number.starts_with(|c: char| c.is_ascii_digit() || c == '.') && !is_line()
    }

    /// Writes the next `len` bytes as they are.
    fn copy(&mut self, len: usize) -> Option<()> {
        let text = self.take(len)?;
        self.out.push_str(text);
        Some(())
    }

    /// Takes the next `len` bytes without writing them.
    fn take(&mut self, len: usize) -> Option<&'f str> {
        let (text, rest) = self.rest.split_at_checked(len)?;
        self.rest = rest;
        Some(text)
    }

    /// Notes that Excel shows `@` before `operand` if it takes one value of it here.
    fn mark(&mut self, operand: ShownOperand) -> Option<()> {
        let level = self.levels.last()?;
        let is_spill = operand.kind == Kind::Spill;
        let is_one = match operand.shape {
            Shape::Several => (operand.is_reference && !is_spill) || !level.takes_arrays,
            Shape::Lines => true,
            Shape::Single | Shape::Union => false,
        };
        if !is_one || !level.mode.intersects() {
            return Some(());
        }
        if is_spill {
            let mut levels = self.levels.iter_mut().rev();
            // A condition of IF gives a result for each of the cells.
            if let Enclosed::Arguments {
                name,
                parameter: Parameter::Stops,
                spreads,
                ..
            } = &mut levels.next()?.enclosed
            {
                *spreads = true;
                return (name == "IF").then_some(());
            }
            // Not measured.
            let selects = |level: &mut Level| {
                let parameter = match level.enclosed {
                    Enclosed::Arguments { parameter, .. } => Some(parameter),
                    _ => None,
                };
                parameter == Some(Parameter::Stops)
            };
            if levels.any(selects) {
                return None;
            }
        }
        self.marks.push(operand.start);
        Some(())
    }

    fn operator(&mut self, operator: char) -> Option<()> {
        if operator == ':' {
            self.join(ReferenceOperator::Range)?;
            return self.copy(1);
        }
        if operator == '%' {
            self.level()?.is_calculated = true;
            return self.copy(1);
        }
        let level = self.level()?;
        level.is_calculated = true;
        level.is_open = true;
        let operand = level.operand.take()?;
        self.mark(operand)?;
        let is_long = ["<=", ">=", "<>"]
            .iter()
            .any(|long| self.rest.starts_with(long));
        self.copy(if is_long { 2 } else { 1 })
    }

    /// Goes on with the operand after an operator between references.
    fn join(&mut self, operator: ReferenceOperator) -> Option<()> {
        let level = self.level()?;
        level.operand.filter(|operand| operand.is_reference)?;
        level.joining = Some(operator);
        level.is_open = true;
        Some(())
    }

    /// Ends the operand that starts at `start`.
    fn end_operand(&mut self, start: usize, shape: Shape, is_reference: bool) -> Option<()> {
        let level = self.level()?;
        let mut operand = ShownOperand {
            shape,
            start,
            is_reference,
            kind: Kind::Other,
        };
        if let Some(operator) = level.joining.take() {
            if !is_reference {
                return None;
            }
            let first = level.operand?;
            operand.start = first.start;
            operand.shape = match operator {
                ReferenceOperator::Union => Shape::Union,
                ReferenceOperator::Intersection
                    if first.shape == Shape::Single || shape == Shape::Single =>
                {
                    Shape::Single
                }
                // One of the areas is calculated.
                _ if first.shape == Shape::Union && level.start != first.start => return None,
                _ => Shape::Several,
            };
        }
        level.operand = Some(operand);
        level.is_open = false;
        Some(())
    }

    /// Ends the expression of the innermost level and gives it as an operand.
    fn end_expression(&mut self) -> Option<ShownOperand> {
        let level = self.level()?;
        if level.is_open {
            return None;
        }
        let operand = level.operand.take()?;
        level.is_open = true;
        if !std::mem::take(&mut level.is_calculated) {
            return Some(operand);
        }
        self.mark(operand)?;
        Some(ShownOperand {
            shape: Shape::Single,
            is_reference: false,
            kind: Kind::Other,
            ..operand
        })
    }

    /// Writes a comma: the end of an argument, or the operator of a union.
    fn next_argument(&mut self) -> Option<()> {
        if let Enclosed::Expression = self.level()?.enclosed {
            if self.levels.len() == 1 {
                return None;
            }
            self.join(ReferenceOperator::Union)?;
            return self.copy(1);
        }
        self.end_argument()?;
        let level = self.level()?;
        let Enclosed::Arguments {
            builtin,
            mode,
            parameter,
            arguments,
            ..
        } = &mut level.enclosed
        else {
            return None;
        };
        *parameter = builtin.parameters.get(arguments.len());
        level.mode = parameter.mode(*mode);
        let takes_arrays = takes_arrays(*parameter);
        self.copy(1)?;
        let outer = self.levels.iter().nth_back(1)?.takes_arrays;
        self.level()?.takes_arrays = outer || takes_arrays;
        Some(())
    }

    /// Ends an argument of a function, which may be omitted.
    fn end_argument(&mut self) -> Option<()> {
        let level = self.level()?;
        let is_omitted = level.is_open && level.operand.is_none() && !level.is_calculated;
        let operand = if is_omitted {
            None
        } else {
            Some(self.end_expression()?)
        };
        let Enclosed::Arguments {
            name,
            parameter,
            arguments,
            spreads,
            ..
        } = &mut self.level()?.enclosed
        else {
            return None;
        };
        arguments.push(operand);
        let Some(operand) = operand else {
            return Some(());
        };
        let is_call = operand.kind == Kind::Call;
        let is_spill = operand.kind == Kind::Spill;
        let is_marked = match (*parameter, operand.shape) {
            (_, Shape::Single) => false,
            (Parameter::Passes, Shape::Several | Shape::Union) => {
                *spreads = true;
                false
            }
            (Parameter::Passes, Shape::Lines) => true,
            (Parameter::Element | Parameter::Selector | Parameter::Stops, Shape::Union) => {
                *spreads = true;
                false
            }
            (_, Shape::Union) => false,
            // Not measured.
            (Parameter::Stops, Shape::Several) if is_spill => return None,
            (Parameter::Stops, Shape::Several) if is_call && !operand.is_reference => return None,
            (Parameter::Whole, Shape::Several) if is_call && operand.is_reference => return None,
            // An array gives a result for each of its elements.
            (Parameter::Selector, Shape::Several)
                if name == "HYPERLINK" && !operand.is_reference && !is_call =>
            {
                *spreads = true;
                false
            }
            (Parameter::Stops, Shape::Several) if !operand.is_reference => {
                if name == "TEXTSPLIT" {
                    return None;
                }
                *spreads = true;
                false
            }
            (Parameter::Whole, Shape::Several) => operand.is_reference,
            (Parameter::FirstCell | Parameter::NoReference, Shape::Several) => {
                !operand.is_reference
            }
            (parameter, Shape::Several) => !parameter.takes_whole(),
            (_, Shape::Lines) => true,
        };
        if is_marked {
            self.mark(operand)?;
        }
        Some(())
    }

    /// Writes a closing parenthesis and ends what it encloses.
    fn close(&mut self) -> Option<()> {
        let level = self.level()?;
        let is_call = matches!(level.enclosed, Enclosed::Arguments { .. });
        if level.is_calculated && matches!(level.enclosed, Enclosed::Intersected) {
            return None;
        }
        let operand = if is_call {
            let Enclosed::Arguments { arguments, .. } = &level.enclosed else {
                return None;
            };
            let is_empty = level.is_open && !level.is_calculated && arguments.is_empty();
            if !is_empty {
                self.end_argument()?;
            }
            None
        } else {
            Some(self.end_expression()?)
        };
        if self.levels.len() < 2 {
            return None;
        }
        let level = self.levels.pop()?;
        self.take(1)?;
        let operand = match (level.enclosed, operand) {
            (Enclosed::Expression, Some(operand)) => {
                self.out.push(')');
                ShownOperand {
                    kind: match operand.kind {
                        Kind::Spill => Kind::Spill,
                        _ => Kind::Other,
                    },
                    ..operand
                }
            }
            (Enclosed::Intersected, Some(operand)) => ShownOperand {
                shape: Shape::Single,
                start: level.start,
                kind: Kind::Other,
                ..operand
            },
            (Enclosed::Spilled, Some(operand)) if operand.is_reference => {
                self.out.push('#');
                ShownOperand {
                    shape: Shape::Several,
                    start: level.start,
                    kind: Kind::Spill,
                    ..operand
                }
            }
            (
                Enclosed::Arguments {
                    name,
                    builtin,
                    arguments,
                    spreads,
                    ..
                },
                None,
            ) => {
                self.out.push(')');
                ShownOperand {
                    shape: if spreads {
                        Shape::Several
                    } else {
                        call_shape(&name, &builtin, &arguments)?
                    },
                    start: level.start,
                    is_reference: matches!(
                        name.as_str(),
                        "CHOOSE" | "IF" | "INDEX" | "INDIRECT" | "OFFSET" | "XLOOKUP"
                    ),
                    kind: match name.as_str() {
                        "MATCH" => Kind::Match,
                        _ => Kind::Call,
                    },
                }
            }
            _ => return None,
        };
        self.end_operand(operand.start, operand.shape, operand.is_reference)?;
        self.set_kind(operand.kind)
    }

    /// Tells what the operand is that ended last, unless it is a part of a joined
    /// reference.
    fn set_kind(&mut self, kind: Kind) -> Option<()> {
        let operand = self.level()?.operand.as_mut()?;
        if operand.shape != Shape::Union {
            operand.kind = kind;
        }
        Some(())
    }

    /// Writes the operand that begins with `first`, or the beginning of one in
    /// parentheses. `start` is where the space before it begins.
    fn operand(&mut self, first: char, start: usize) -> Option<()> {
        match first {
            '"' => {
                self.string()?;
                self.end_operand(start, Shape::Single, false)
            }
            '(' => {
                self.copy(1)?;
                let Level {
                    mode, takes_arrays, ..
                } = *self.level()?;
                let level = Level::new(Enclosed::Expression, start, mode, takes_arrays);
                self.levels.push(level);
                Some(())
            }
            '{' => {
                self.array_constant()?;
                self.end_operand(start, Shape::Several, false)
            }
            '#' => {
                self.error_literal()?;
                self.end_operand(start, Shape::Single, false)
            }
            '\'' => {
                let sheet = self.sheet()?;
                self.reference(sheet, start)
            }
            _ => self.word(start),
        }
    }

    /// Writes a text in quotation marks.
    fn string(&mut self) -> Option<()> {
        let len = quoted_len(self.rest, '"')?;
        self.copy(len)
    }

    fn error_literal(&mut self) -> Option<()> {
        const CODES: [&str; 7] = [
            "#DIV/0!", "#N/A", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!",
        ];
        let is_next = |code: &&str| {
            let start = self.rest.get(..code.len());
            start.is_some_and(|start| start.eq_ignore_ascii_case(code))
        };
        let code = CODES.into_iter().find(is_next)?;
        self.take(code.len())?;
        self.out.push_str(code);
        Some(())
    }

    /// Writes the elements of an array constant, without space between them.
    fn array_constant(&mut self) -> Option<()> {
        self.copy(1)?;
        loop {
            self.rest = self.rest.trim_start_matches(' ');
            if self.rest.starts_with('-') {
                self.copy(1)?;
            }
            match self.rest.chars().next()? {
                '"' => self.string()?,
                '#' => self.error_literal()?,
                '0'..='9' | '.' => {
                    self.number()?;
                }
                _ => {
                    let word = self.take(word_len(self.rest))?;
                    self.out.push_str(logical(word)?);
                }
            }
            self.rest = self.rest.trim_start_matches(' ');
            match self.rest.chars().next()? {
                ',' | ';' => self.copy(1)?,
                '}' => return self.copy(1),
                _ => return None,
            }
        }
    }

    /// Writes a number and gives its value.
    fn number(&mut self) -> Option<f64> {
        let digits =
            |text: &str| text.len() - text.trim_start_matches(|c: char| c.is_ascii_digit()).len();
        let bytes = self.rest.as_bytes();
        let mut len = digits(self.rest);
        if bytes.get(len) == Some(&b'.') {
            len += 1 + digits(self.rest.get(len + 1..)?);
        }
        if matches!(bytes.get(len), Some(b'e' | b'E')) {
            len += 1 + usize::from(matches!(bytes.get(len + 1), Some(b'+' | b'-')));
            len += digits(self.rest.get(len..)?);
        }
        let literal = self.take(len)?;
        if self.rest.starts_with(is_word_char) {
            return None;
        }
        self.out.push_str(&shown_number(literal)?);
        literal.parse().ok()
    }

    /// Writes an operand that begins with a letter, a digit, or a dollar sign.
    fn word(&mut self, start: usize) -> Option<()> {
        let len = word_len(self.rest);
        let (word, after) = self.rest.split_at_checked(len)?;
        match after.chars().next() {
            Some('(') => return self.open_call(word, start),
            Some('[') => return self.table_reference(start),
            Some('!') => {
                let sheet = self.sheet()?;
                return self.reference(sheet, start);
            }
            _ => {}
        }
        if let Some(word) = logical(word) {
            self.take(len)?;
            self.out.push_str(word);
            return self.end_operand(start, Shape::Single, false);
        }
        let is_line = || after.starts_with(':') && Corner::parse(word).is_some();
        if word.starts_with(|c: char| c.is_ascii_digit() || c == '.') && !is_line() {
            let number = self.number()?;
            self.end_operand(start, Shape::Single, false)?;
            return self.set_kind(Kind::Number(number));
        }
        if Corner::parse(word).is_some_and(|corner| corner.is_cell() || is_line()) {
            return self.reference(None, start);
        }
        self.name(word, start)
    }

    /// Writes the name of a function and the parenthesis after it.
    fn open_call(&mut self, word: &str, start: usize) -> Option<()> {
        let upper = word.to_ascii_uppercase();
        let name = strip_function_prefix(&upper);
        let prefix = upper.strip_suffix(name)?;
        self.take(word.len() + 1)?;
        let level = self.level()?;
        let (outer, mut mode) = (level.takes_arrays, level.mode);
        if name == "TRANSPOSE" {
            mode = mode.of_branch();
        }
        let enclosed = match name {
            "SINGLE" if !prefix.is_empty() => {
                self.out.push('@');
                Enclosed::Intersected
            }
            "ANCHORARRAY" if !prefix.is_empty() => Enclosed::Spilled,
            _ => {
                let expected = function_prefix(name).unwrap_or_default();
                if !prefix.eq_ignore_ascii_case(expected) {
                    return None;
                }
                let builtin = builtin(name)?;
                self.out.push_str(name);
                self.out.push('(');
                let parameter = builtin.parameters.get(0);
                let enclosed = Enclosed::Arguments {
                    name: name.to_string(),
                    builtin,
                    mode,
                    parameter,
                    arguments: Vec::new(),
                    spreads: false,
                };
                let takes_arrays = outer || takes_arrays(parameter);
                let level = Level::new(enclosed, start, parameter.mode(mode), takes_arrays);
                self.levels.push(level);
                return Some(());
            }
        };
        self.levels.push(Level::new(enclosed, start, mode, outer));
        Some(())
    }

    /// Takes the name of a sheet and the exclamation mark after it, and gives the
    /// text that Excel shows for both.
    fn sheet(&mut self) -> Option<Option<String>> {
        let name = if self.rest.starts_with('\'') {
            let quoted = self.take(quoted_len(self.rest, '\'')?)?;
            let name = quoted.strip_prefix('\'')?.strip_suffix('\'')?;
            name.replace("''", "'")
        } else {
            self.take(word_len(self.rest))?.to_string()
        };
        if self.take(1)? != "!" {
            return None;
        }
        let charged = self.ctx.charge_evaluation_work(self.sheets.len() as u64);
        if let Err(error) = charged {
            self.error = Some(error);
            return None;
        }
        let mut sheets = self.sheets.iter();
        let name = sheets.find(|sheet| sheet_names_equal(sheet, &name))?;
        Some(Some(if needs_quotes_in_formula(name) {
            format!("'{}'!", name.replace('\'', "''"))
        } else {
            format!("{name}!")
        }))
    }

    /// Writes a cell or a range on `sheet`.
    fn reference(&mut self, sheet: Option<String>, start: usize) -> Option<()> {
        let sheet = sheet.unwrap_or_default();
        let first = Corner::parse(self.take(word_len(self.rest))?)?;
        let before_colon = self.rest;
        let mut end = None;
        if let Some(rest) = self.rest.strip_prefix(':') {
            self.rest = rest;
            let is_named = rest.starts_with('\'')
                || rest
                    .get(word_len(rest)..)
                    .is_some_and(|after| after.starts_with('!'));
            let end_sheet = if is_named {
                self.sheet()?.unwrap_or_default()
            } else {
                String::new()
            };
            if is_named && end_sheet != sheet {
                return None;
            }
            let word = self.take(word_len(self.rest))?;
            let is_corner = !self.rest.starts_with(['(', '[', '!']);
            end = Corner::parse(word)
                .filter(|corner| is_corner && first.has_kind_of(corner))
                .map(|corner| (end_sheet, corner));
            if end.is_none() {
                self.rest = before_colon;
            }
        }
        self.out.push_str(&sheet);
        let Some((end_sheet, second)) = end else {
            if !first.is_cell() {
                return None;
            }
            first.write(&mut self.out)?;
            return self.end_operand(start, Shape::Single, true);
        };
        let (first, last) = first.in_order(second);
        let kind = first.range_to(&last);
        first.write(&mut self.out)?;
        self.out.push(':');
        self.out.push_str(&end_sheet);
        last.write(&mut self.out)?;
        let is_joined = self.level()?.joining.is_some();
        self.end_operand(start, Shape::Several, true)?;
        self.set_kind(if is_joined { Kind::Other } else { kind })
    }

    /// Writes a defined name. The formula it stands for tells whether it has one
    /// value.
    fn name(&mut self, word: &str, start: usize) -> Option<()> {
        let Place { sheet, col, row } = self.place;
        let mut expr = Expr::Name(word.to_string());
        let workbook = self.ctx.workbook()?;
        let resolved = workbook.resolve_names(&mut expr, sheet, col, row);
        let defined = resolved.and_then(|is_resolved| {
            let defined = workbook.defined_name(word)?;
            Ok(is_resolved.then(|| defined.unwrap_or_else(|| word.to_string())))
        });
        let shown = match defined {
            Ok(shown) => shown?,
            Err(error) => {
                self.error = Some(error);
                return None;
            }
        };
        let (shape, is_reference) = match expr {
            Expr::CellRef(_) => (Shape::Single, true),
            Expr::Range { .. } => (Shape::Several, true),
            Expr::Number(_) | Expr::String(_) | Expr::Bool(_) => (Shape::Single, false),
            Expr::Array(_) => (Shape::Several, false),
            Expr::Error(code) if code == "#NAME?" => (Shape::Several, true),
            _ => return None,
        };
        self.take(word.len())?;
        self.out.push_str(&shown);
        self.end_operand(start, shape, is_reference)
    }

    /// Writes a reference to a part of a table.
    fn table_reference(&mut self, start: usize) -> Option<()> {
        const THIS_ROW: &str = "[#This Row],";

        self.copy(word_len(self.rest))?;
        let text = self.take(bracketed_len(self.rest)?)?;
        let inner = text.strip_prefix('[')?.strip_suffix(']')?;
        let starts_with = |start: &str| {
            let first = inner.get(..start.len());
            first.is_some_and(|first| first.eq_ignore_ascii_case(start))
        };
        if !starts_with(THIS_ROW) {
            if !inner.is_empty() {
                self.out.push_str(text);
            }
            let is_span = inner.contains("]:[");
            if !is_span && ["[#Headers],", "[#Totals],"].into_iter().any(starts_with) {
                return self.end_operand(start, Shape::Single, true);
            }
            // Where one value is expected, Excel puts the current row in place of a
            // column.
            let level = self.level()?;
            let is_whole = matches!(&level.enclosed, Enclosed::Arguments { parameter, .. }
                if parameter.takes_whole())
                && !level.is_calculated
                && self.rest.starts_with([',', ')']);
            if !is_whole && !(is_span && inner.starts_with('[') && !inner.starts_with("[#")) {
                return None;
            }
            return self.end_operand(start, Shape::Several, true);
        }
        let rest = inner.get(THIS_ROW.len()..)?;
        let is_span = rest.contains("]:[");
        let column = rest.strip_prefix('[')?.strip_suffix(']')?;
        let is_plain = column.chars().all(|ch| ch.is_alphanumeric() || ch == '_');
        self.out.push_str("[@");
        self.out.push_str(if is_plain { column } else { rest });
        self.out.push(']');
        let shape = if is_span {
            Shape::Several
        } else {
            Shape::Single
        };
        self.end_operand(start, shape, true)
    }
}

/// Whether a function takes all values of an array for `parameter`, also of one that is
/// calculated inside the argument.
fn takes_arrays(parameter: Parameter) -> bool {
    parameter.takes_whole() || parameter == Parameter::Whole
}

/// How many values a call of the function `name` gives, or `None` when that is not
/// known.
fn call_shape(name: &str, builtin: &Builtin, arguments: &[Option<ShownOperand>]) -> Option<Shape> {
    let argument = |index: usize| arguments.get(index).copied().flatten();
    let is_one_cell =
        |index: usize| argument(index).is_none_or(|operand| operand.shape == Shape::Single);
    let kind = |index: usize| argument(index).map(|operand| operand.kind);
    // Whether a row or column number of INDEX selects one line as far as Excel looks.
    let selects_one = |index: usize| match kind(index) {
        Some(Kind::Number(number)) => Some(number >= 1.0 && number.fract() == 0.0),
        Some(Kind::Match) => Some(true),
        // Not measured, as for XMATCH.
        Some(Kind::Call) => None,
        _ => Some(false),
    };
    let is_single = match name {
        "CHOOSECOLS" | "FILTER" | "FREQUENCY" | "GROWTH" | "IFS" | "INDIRECT" | "LINEST"
        | "LOGEST" | "MINVERSE" | "MMULT" | "MODE.MULT" | "MUNIT" | "RANDARRAY" | "SEQUENCE"
        | "SORT" | "SORTBY" | "SWITCH" | "TAKE" | "TEXTSPLIT" | "TOCOL" | "TRANSPOSE" | "TREND"
        | "UNIQUE" | "VSTACK" => false,
        "CHOOSEROWS" | "DROP" | "EXPAND" | "HSTACK" | "TOROW" | "TRIMRANGE" | "WRAPCOLS"
        | "WRAPROWS" => return None,
        "CELL" => return Some(Shape::Lines),
        "COLUMN" | "FORMULATEXT" | "ISFORMULA" | "ROW" => {
            return Some(if is_one_cell(0) {
                Shape::Single
            } else {
                Shape::Lines
            });
        }
        "INDEX" if arguments.len() == 2 => {
            let table = argument(0)?;
            // Whether a call gives an array here depends on its arguments.
            if table.shape == Shape::Single && !table.is_reference && table.kind != Kind::Other {
                return None;
            }
            table.is_reference && selects_one(1)?
        }
        "INDEX" => selects_one(1)? && selects_one(2)?,
        "OFFSET" if arguments.len() > 3 => {
            let is_one = |index: usize| kind(index) == Some(Kind::Number(1.0));
            is_one(3) && is_one(4)
        }
        "OFFSET" => is_one_cell(0),
        "XLOOKUP" => match (kind(1), kind(2)) {
            (Some(Kind::Range(1, _)), Some(Kind::Range(1, _)))
            | (Some(Kind::Range(_, 1)), Some(Kind::Range(_, 1))) => true,
            (Some(Kind::Range(..)), Some(Kind::Range(..))) => false,
            _ => return None,
        },
        "AGGREGATE" | "AREAS" | "ISREF" | "NETWORKDAYS.INTL" | "PERCENTOF" | "SHEET" | "SHEETS"
        | "SUBTOTAL" | "WORKDAY.INTL" | "XMATCH" => true,
        _ if builtin.gives_array => return None,
        _ => true,
    };
    Some(if is_single {
        Shape::Single
    } else {
        Shape::Several
    })
}

/// Whether `ch` belongs to a name, a cell reference, or a number.
fn is_word_char(ch: char) -> bool {
    ch.is_alphanumeric() || matches!(ch, '_' | '.' | '$' | '\\' | '?')
}

/// The number of bytes of the name, reference, or number at the start of `text`.
fn word_len(text: &str) -> usize {
    text.find(|ch| !is_word_char(ch)).unwrap_or(text.len())
}

/// TRUE or FALSE if `word` is one of them in any letter case.
fn logical(word: &str) -> Option<&'static str> {
    ["TRUE", "FALSE"]
        .into_iter()
        .find(|name| name.eq_ignore_ascii_case(word))
}

/// The number of bytes of the quoted text at the start of `text`, in which a doubled
/// `quote` stands for one.
fn quoted_len(text: &str, quote: char) -> Option<usize> {
    let mut quotes = text.char_indices().skip(1).filter(|(_, ch)| *ch == quote);
    loop {
        let (index, _) = quotes.next()?;
        if !text.get(index + 1..)?.starts_with(quote) {
            return Some(index + 1);
        }
        quotes.next()?;
    }
}

/// The number of bytes of the text in brackets at the start of `text`, in which an
/// apostrophe escapes the next character.
fn bracketed_len(text: &str) -> Option<usize> {
    let mut depth = 0_usize;
    let mut chars = text.char_indices();
    while let Some((index, ch)) = chars.next() {
        match ch {
            '\'' => {
                chars.next()?;
            }
            '[' => depth += 1,
            ']' if depth == 1 => return Some(index + 1),
            ']' => depth -= 1,
            _ => {}
        }
    }
    None
}

/// The most characters of a number that is shown without an exponent.
const MAX_PLAIN_NUMBER_LEN: usize = 21;

/// The number `literal` as Excel shows it: up to 15 digits, with an exponent only when
/// it is long without one.
fn shown_number(literal: &str) -> Option<String> {
    let (mantissa, exponent) = match literal.split_once(['e', 'E']) {
        Some((mantissa, exponent)) => (mantissa, exponent.parse::<i64>().ok()?),
        None => (literal, 0),
    };
    let (whole, fraction) = mantissa.split_once('.').unwrap_or((mantissa, ""));
    let digits = format!("{whole}{fraction}");
    let significant = digits.trim_start_matches('0');
    let kept = significant.get(..15).unwrap_or(significant);
    let kept = kept.trim_end_matches('0');
    if kept.is_empty() {
        return (!digits.is_empty()).then(|| "0".to_string());
    }
    // The exponent of the first digit that is not 0.
    let zeros = i64::try_from(digits.len() - significant.len()).ok()?;
    let exponent = i64::try_from(whole.len())
        .ok()?
        .checked_sub(zeros + 1)?
        .checked_add(exponent)?;
    let size = usize::try_from(exponent.unsigned_abs()).ok()?;
    if size < MAX_PLAIN_NUMBER_LEN {
        let shown = if exponent < 0 {
            format!("0.{}{kept}", "0".repeat(size - 1))
        } else {
            match kept.split_at_checked(size + 1) {
                Some((whole, "")) => whole.to_string(),
                Some((whole, fraction)) => format!("{whole}.{fraction}"),
                None => format!("{kept:0<width$}", width = size + 1),
            }
        };
        if shown.len() <= MAX_PLAIN_NUMBER_LEN {
            return Some(shown);
        }
    }
    let (first, others) = kept.split_at_checked(1)?;
    let point = if others.is_empty() { "" } else { "." };
    let sign = if exponent < 0 { '-' } else { '+' };
    Some(format!("{first}{point}{others}E{sign}{size:02}"))
}

/// A cell, a whole column, or a whole row, each with whether it is absolute.
#[derive(Clone, Copy)]
struct Corner {
    col: Option<(u32, bool)>,
    row: Option<(u32, bool)>,
}

impl Corner {
    fn parse(word: &str) -> Option<Self> {
        let absolute = |text: &mut &str| {
            let rest = text.strip_prefix('$');
            *text = rest.unwrap_or(text);
            rest.is_some()
        };
        let mut rest = word;
        let mut is_absolute = absolute(&mut rest);
        let letters = rest.len()
            - rest
                .trim_start_matches(|ch: char| ch.is_ascii_alphabetic())
                .len();
        let (name, mut rest) = rest.split_at_checked(letters)?;
        let mut col = None;
        if !name.is_empty() {
            col = Some((column_name_to_number(name).ok()?, is_absolute));
            if rest.is_empty() {
                return Some(Corner { col, row: None });
            }
            is_absolute = absolute(&mut rest);
        }
        if rest.is_empty() || !rest.bytes().all(|byte| byte.is_ascii_digit()) {
            return None;
        }
        let row = rest.parse().ok()?;
        (1..=MAX_ROWS).contains(&row).then_some(Corner {
            col,
            row: Some((row, is_absolute)),
        })
    }

    fn is_cell(&self) -> bool {
        self.col.is_some() && self.row.is_some()
    }

    fn has_kind_of(&self, other: &Self) -> bool {
        self.col.is_some() == other.col.is_some() && self.row.is_some() == other.row.is_some()
    }

    /// The numbers of columns and rows from this corner to `last`, 0 for whole lines.
    fn range_to(&self, last: &Self) -> Kind {
        let count = |first: Option<(u32, bool)>, last: Option<(u32, bool)>| match (first, last) {
            (Some((first, _)), Some((last, _))) => u64::from(last.abs_diff(first)) + 1,
            _ => 0,
        };
        Kind::Range(count(self.col, last.col), count(self.row, last.row))
    }

    /// The top left and the bottom right corner of the range between both.
    fn in_order(self, other: Self) -> (Self, Self) {
        let order = |first: Option<(u32, bool)>, second: Option<(u32, bool)>| {
            let number = |line: Option<(u32, bool)>| line.map(|(number, _)| number);
            if number(first) <= number(second) {
                (first, second)
            } else {
                (second, first)
            }
        };
        let (left, right) = order(self.col, other.col);
        let (top, bottom) = order(self.row, other.row);
        let corner = |col, row| Corner { col, row };
        // Excel shows cells over the whole width or height of a sheet as rows or columns,
        // unless only one of the ends that this leaves out is absolute.
        let is_whole = |first: Option<(u32, bool)>, last: Option<(u32, bool)>, limit: u32| {
            matches!((first, last), (Some((1, first)), Some((last, is_absolute)))
                if last == limit && first == is_absolute)
        };
        if top.is_some() && is_whole(left, right, MAX_COLUMNS) {
            return (corner(None, top), corner(None, bottom));
        }
        if left.is_some() && is_whole(top, bottom, MAX_ROWS) {
            return (corner(left, None), corner(right, None));
        }
        (corner(left, top), corner(right, bottom))
    }

    fn write(&self, out: &mut String) -> Option<()> {
        let dollar = |is_absolute: bool| if is_absolute { "$" } else { "" };
        if let Some((col, is_absolute)) = self.col {
            out.push_str(dollar(is_absolute));
            out.push_str(&column_number_to_name(col).ok()?);
        }
        if let Some((row, is_absolute)) = self.row {
            out.push_str(dollar(is_absolute));
            out.push_str(&row.to_string());
        }
        Some(())
    }
}
