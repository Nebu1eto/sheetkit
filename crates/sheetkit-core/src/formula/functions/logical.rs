//! Logical formula functions: TRUE, FALSE, IFERROR, IFNA, IFS, SWITCH, XOR.

use crate::cell::CellValue;
use crate::error::{Error, Result};
use crate::formula::ast::Expr;
use crate::formula::eval::{blank_as_zero, coerce_to_bool, Evaluator};
use crate::formula::functions::conversion::checked_trunc_count;
use crate::formula::functions::lambda::is_local;
use crate::formula::functions::reads::unwrapped;
use crate::formula::functions::{check_arg_count, error_code, tally_logicals};
use crate::formula::value::{result_shape, Mode, Operand, Value};

/// TRUE() - returns boolean TRUE.
pub fn fn_true(args: &[Expr], _ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("TRUE", args, 0, 0)?;
    Ok(CellValue::Bool(true))
}

/// FALSE() - returns boolean FALSE.
pub fn fn_false(args: &[Expr], _ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("FALSE", args, 0, 0)?;
    Ok(CellValue::Bool(false))
}

/// IFERROR(value, value_if_error) - returns value_if_error if the first arg
/// is an error value. A failure that aborts the calculation, such as a
/// resource limit or a circular reference, is not replaced.
pub fn fn_iferror(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("IFERROR", args, 2, 2)?;
    match ctx.eval_expr(&args[0])? {
        CellValue::Error(_) => ctx.eval_expr(&args[1]),
        value => Ok(value),
    }
}

/// IFNA(value, value_if_na) - returns value_if_na if the first arg is #N/A.
/// Failures that abort the calculation are not replaced, as in IFERROR.
pub fn fn_ifna(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("IFNA", args, 2, 2)?;
    match ctx.eval_expr(&args[0])? {
        CellValue::Error(error) if error == "#N/A" => ctx.eval_expr(&args[1]),
        value => Ok(value),
    }
}

/// IFS(condition1, value1, [condition2, value2], ...) - evaluates conditions in order.
pub fn fn_ifs(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    if args.len() < 2 || !args.len().is_multiple_of(2) {
        return Err(Error::WrongArgCount {
            name: "IFS".to_string(),
            expected: "even number >= 2".to_string(),
            got: args.len(),
        });
    }
    let mut i = 0;
    while i < args.len() {
        let cond = ctx.eval_expr(&args[i])?;
        if coerce_to_bool(&cond)? {
            return ctx.eval_expr(&args[i + 1]);
        }
        i += 2;
    }
    Ok(CellValue::Error("#N/A".to_string()))
}

/// SWITCH(expression, value1, result1, \[value2, result2\], ..., \[default\]) - matches a value,
/// comparing like the `=` operator.
pub fn fn_switch(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    if args.len() < 3 {
        return Err(Error::WrongArgCount {
            name: "SWITCH".to_string(),
            expected: "3 or more".to_string(),
            got: args.len(),
        });
    }
    let expr_val = ctx.eval_expr(&args[0])?;
    let pairs_end = if args.len().is_multiple_of(2) {
        // Even: has a default value at the end
        args.len() - 1
    } else {
        args.len()
    };
    let mut i = 1;
    while i + 1 < pairs_end {
        let case_val = ctx.eval_expr(&args[i])?;
        if ctx.compare_values(&expr_val, &case_val)?.is_eq() {
            return ctx.eval_expr(&args[i + 1]);
        }
        i += 2;
    }
    // Check for default value
    if args.len().is_multiple_of(2) {
        ctx.eval_expr(&args[args.len() - 1])
    } else {
        Ok(CellValue::Error("#N/A".to_string()))
    }
}

/// A missing element of an array: #N/A.
pub(crate) fn not_available() -> CellValue {
    CellValue::Error("#N/A".to_string())
}

/// The element of `operand` for the 0-based `row` and `column` of a result.
pub(crate) fn element(operand: &Operand, row: usize, column: usize) -> CellValue {
    operand
        .get(row, column)
        .cloned()
        .unwrap_or_else(not_available)
}

/// The result of a function that returns one of its arguments, when the choice
/// differs from element to element. `operands` are the arguments, and `choose`
/// gives the index of the one to return for a row and column, or an error. A
/// blank becomes 0. Charges the elements of the operands after the first three, which
/// `choose` goes through.
pub(crate) fn choose_elements(
    operands: &[Operand],
    ctx: &mut Evaluator,
    choose: impl Fn(&Evaluator, usize, usize) -> Result<usize>,
) -> Result<Value> {
    let (_, stored_rows, columns) = result_shape(operands);
    let count = (stored_rows as u64).saturating_mul(columns as u64);
    ctx.charge_match_work(count.saturating_mul(operands.len().saturating_sub(3) as u64))?;
    ctx.fill_array(operands, |ctx, row, column| {
        let chosen = choose(ctx, row, column)?;
        let Some(operand) = operands.get(chosen) else {
            return Ok(not_available());
        };
        Ok(blank_as_zero(element(operand, row, column)))
    })
}

/// The arguments `args` as operands of [`choose_elements`], of which a reference is
/// read as in `reads`.
fn spread_operands(
    args: &[Expr],
    ctx: &mut Evaluator,
    mode: Mode,
    reads: Mode,
) -> Result<Vec<Operand>> {
    args.iter()
        .map(|arg| {
            let value = ctx.eval_value(arg, mode)?;
            ctx.settle(value, reads)
        })
        .collect()
}

/// The logical value of an element, or its error.
fn element_truth(operand: &Operand, row: usize, column: usize) -> Result<bool> {
    match operand.get(row, column) {
        Some(CellValue::Error(code)) => Err(Error::FormulaError(code.clone())),
        Some(value) => coerce_to_bool(value),
        None => Err(Error::FormulaError("#N/A".to_string())),
    }
}

/// The value of an element that is compared with others, or its error.
fn compared_element(operand: &Operand, row: usize, column: usize) -> Result<&CellValue> {
    match operand.get(row, column) {
        Some(CellValue::Error(code)) => Err(Error::FormulaError(code.clone())),
        Some(value) => Ok(value),
        None => Err(Error::FormulaError("#N/A".to_string())),
    }
}

/// The value of a condition or selector that is not an array, or its error.
pub(crate) fn one_value(value: CellValue) -> Result<CellValue> {
    match value {
        CellValue::Error(code) => Err(Error::FormulaError(code)),
        value => Ok(value),
    }
}

/// IF for array calculation: returns a reference as it is, and chooses for each
/// element when the condition is an array.
pub(crate) fn if_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    check_arg_count("IF", args, 1, 3)?;
    let reads = mode.of_choice();
    let condition = ctx.eval_operand(&args[0], mode.of_condition())?;
    let mode = mode.of_branch();
    let condition = match condition {
        Operand::Scalar(value) => {
            let truth = coerce_to_bool(&one_value(value)?)?;
            return match args.get(if truth { 1 } else { 2 }) {
                Some(arg) => ctx.eval_value(arg, mode),
                None => Ok(Value::Scalar(CellValue::Bool(truth))),
            };
        }
        condition => condition,
    };
    let mut operands = vec![condition];
    operands.extend(spread_operands(&args[1..], ctx, mode, reads)?);
    if_elements(operands, ctx)
}

/// IF for each element. `operands` are the condition and the branches that the
/// call has.
pub(crate) fn if_elements(mut operands: Vec<Operand>, ctx: &mut Evaluator) -> Result<Value> {
    for truth in [true, false].iter().skip(operands.len() - 1) {
        operands.push(Operand::Scalar(CellValue::Bool(*truth)));
    }
    choose_elements(&operands, ctx, |_, row, column| {
        element_truth(&operands[0], row, column).map(|truth| if truth { 1 } else { 2 })
    })
}

/// IFS for array calculation; see [`if_value`]. Every reference is an array when a
/// condition is one.
pub(crate) fn ifs_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    let mode = mode.of_branch();
    if args.len() < 2 || !args.len().is_multiple_of(2) {
        return fn_ifs(args, ctx).map(Value::Scalar);
    }
    let mut operands = Vec::new();
    for pair in args.as_chunks::<2>().0 {
        let condition = ctx.eval_operand(&pair[0], mode.of_condition())?;
        if let (Operand::Scalar(value), true) = (&condition, operands.is_empty()) {
            if coerce_to_bool(&one_value(value.clone())?)? {
                return ctx.eval_value(&pair[1], mode);
            }
            continue;
        }
        operands.push(condition);
        operands.extend(spread_operands(&pair[1..], ctx, mode, Mode::Formula)?);
    }
    if operands.is_empty() {
        return Ok(Value::Scalar(not_available()));
    }
    choose_elements(&operands, ctx, |_, row, column| {
        for index in (0..operands.len()).step_by(2) {
            if element_truth(&operands[index], row, column)? {
                return Ok(index + 1);
            }
        }
        Ok(usize::MAX)
    })
}

/// SWITCH for array calculation; see [`ifs_value`].
pub(crate) fn switch_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    let mode = mode.of_branch();
    if args.len() < 3 {
        return fn_switch(args, ctx).map(Value::Scalar);
    }
    let selector = match ctx.eval_operand(&args[0], mode.of_condition())? {
        Operand::Scalar(value) => Operand::Scalar(one_value(value)?),
        selector => selector,
    };
    let mut operands = vec![selector];
    let mut rest = &args[1..];
    while let [case, result, others @ ..] = rest {
        rest = others;
        let case = ctx.eval_operand(case, mode.of_condition())?;
        if let ([Operand::Scalar(selector)], Operand::Scalar(case)) = (&operands[..], &case) {
            if let Some(code) = error_code(case) {
                return Err(Error::FormulaError(code.to_string()));
            }
            if ctx.compare_values(selector, case)?.is_eq() {
                return ctx.eval_value(result, mode);
            }
            continue;
        }
        operands.push(case);
        let result = std::slice::from_ref(result);
        operands.extend(spread_operands(result, ctx, mode, Mode::Formula)?);
    }
    if let ([_], [default]) = (&operands[..], rest) {
        return ctx.eval_value(default, mode);
    }
    if operands.len() == 1 && matches!(operands[0], Operand::Scalar(_)) {
        return Ok(Value::Scalar(not_available()));
    }
    operands.extend(spread_operands(rest, ctx, mode, Mode::Formula)?);
    choose_elements(&operands, ctx, |ctx, row, column| {
        let selector = compared_element(&operands[0], row, column)?;
        for index in (1..operands.len() - 1).step_by(2) {
            let case = compared_element(&operands[index], row, column)?;
            if ctx.compare_values(selector, case)?.is_eq() {
                return Ok(index + 1);
            }
        }
        // The default value, if there is one.
        Ok(if rest.is_empty() {
            usize::MAX
        } else {
            operands.len() - 1
        })
    })
}

/// CHOOSE for array calculation; see [`if_value`].
pub(crate) fn choose_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    let reads = mode.of_choice();
    let mode = mode.of_branch();
    check_arg_count("CHOOSE", args, 2, 255)?;
    let choice = |ctx: &Evaluator, value: &CellValue| -> Result<usize> {
        match checked_trunc_count(ctx.number(&one_value(value.clone())?)?) {
            Some(index) if (1..args.len()).contains(&index) => Ok(index),
            _ => Err(Error::FormulaError("#VALUE!".to_string())),
        }
    };
    let index = match ctx.eval_operand(&args[0], mode.of_condition())? {
        Operand::Scalar(value) => {
            let index = choice(ctx, &value)?;
            return ctx.eval_value(&args[index], mode);
        }
        index => index,
    };
    let mut operands = vec![index];
    operands.extend(spread_operands(&args[1..], ctx, mode, reads)?);
    choose_elements(&operands, ctx, |ctx, row, column| {
        choice(ctx, &element(&operands[0], row, column))
    })
}

/// The second argument `arg` of IFERROR or IFNA in a call in `mode`, given its
/// `value`. In an ordinary formula a reference gives one cell, also when a function
/// selects its cells.
pub(crate) fn replacement(
    arg: &Expr,
    value: Value,
    ctx: &mut Evaluator,
    mode: Mode,
) -> Result<Operand> {
    let is_lambda = match unwrapped(arg) {
        Expr::Call { .. } => true,
        Expr::Function { name, .. } => is_local(name),
        // What stands for a call in the body of a lambda.
        Expr::NameValue(formula) => matches!(**formula, Expr::Missing),
        _ => false,
    };
    if mode.intersects() && is_lambda && matches!(value, Value::Reference(_)) {
        return Err(ctx.cannot_calculate("cells that a lambda gives in the place of an error"));
    }
    let mode = if mode.intersects() {
        Mode::Cell
    } else {
        mode.of_condition()
    };
    ctx.settle_operand(arg, value, mode)
}

/// IFERROR and IFNA for array calculation: `is_replaced` tells which errors give
/// the second argument. In an ordinary formula an array spreads only in the
/// argument of a parameter that takes arrays, and else gives its first element.
fn replace_errors(
    args: &[Expr],
    ctx: &mut Evaluator,
    mode: Mode,
    is_replaced: impl Fn(&CellValue) -> bool,
) -> Result<Value> {
    let outer = mode;
    let mode = mode.of_condition();
    let value = match ctx.eval_value(&args[0], mode)? {
        Value::Lambda(lambda) => return Ok(Value::Lambda(lambda)),
        value => ctx.settle_operand(&args[0], value, mode)?,
    };
    let replaced = |ctx: &mut Evaluator| {
        let value = ctx.eval_value(&args[1], mode)?;
        replacement(&args[1], value, ctx, outer)
    };
    if outer.intersects() {
        let value = value.into_first();
        if !is_replaced(&value) {
            return Ok(Value::Scalar(value));
        }
        return Ok(Value::Scalar(replaced(ctx)?.into_first()));
    }
    let value = match value {
        Operand::Scalar(value) if !is_replaced(&value) => return Ok(Value::Scalar(value)),
        Operand::Scalar(_) => return replaced(ctx).map(Value::from),
        value => value,
    };
    let operands = [value, replaced(ctx)?];
    choose_elements(&operands, ctx, |_, row, column| {
        let value = operands[0].get(row, column);
        Ok(usize::from(value.is_none_or(&is_replaced)))
    })
}

/// IFERROR for array calculation; see [`replace_errors`].
pub(crate) fn iferror_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    check_arg_count("IFERROR", args, 2, 2)?;
    replace_errors(args, ctx, mode, |value| {
        matches!(value, CellValue::Error(_))
    })
}

/// IFNA for array calculation; see [`replace_errors`].
pub(crate) fn ifna_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    check_arg_count("IFNA", args, 2, 2)?;
    replace_errors(
        args,
        ctx,
        mode,
        |value| matches!(value, CellValue::Error(code) if code == "#N/A"),
    )
}

/// XOR(logical1, \[logical2\], ...) - returns TRUE if an odd number of arguments are TRUE;
/// reads its arguments as AND does.
pub fn fn_xor(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("XOR", args, 1, 255)?;
    Ok(match tally_logicals(args, ctx)? {
        Some(tally) => CellValue::Bool(!tally.trues.is_multiple_of(2)),
        None => CellValue::Error("#VALUE!".to_string()),
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::formula::eval::{evaluate, CellSnapshot};
    use crate::formula::parser::parse_formula;

    fn eval(formula: &str) -> CellValue {
        let snap = CellSnapshot::new("Sheet1".to_string());
        let expr = parse_formula(formula).unwrap();
        evaluate(&expr, &snap).unwrap()
    }

    #[test]
    fn test_iferror_no_error() {
        assert_eq!(eval(r#"IFERROR(42,"error")"#), CellValue::Number(42.0));
    }

    #[test]
    fn test_iferror_with_error() {
        assert_eq!(
            eval(r#"IFERROR(1/0,"error")"#),
            CellValue::String("error".to_string())
        );
    }

    #[test]
    fn test_ifna_no_na() {
        assert_eq!(eval(r#"IFNA(42,"not found")"#), CellValue::Number(42.0));
    }

    #[test]
    fn test_ifs_first_true() {
        assert_eq!(
            eval(r#"IFS(TRUE,"first",TRUE,"second")"#),
            CellValue::String("first".to_string())
        );
    }

    #[test]
    fn test_ifs_second_true() {
        assert_eq!(
            eval(r#"IFS(FALSE,"first",TRUE,"second")"#),
            CellValue::String("second".to_string())
        );
    }

    #[test]
    fn test_ifs_none_true() {
        assert_eq!(
            eval(r#"IFS(FALSE,"first",FALSE,"second")"#),
            CellValue::Error("#N/A".to_string())
        );
    }

    #[test]
    fn test_switch_match() {
        assert_eq!(
            eval(r#"SWITCH(2,1,"one",2,"two",3,"three")"#),
            CellValue::String("two".to_string())
        );
    }

    #[test]
    fn test_switch_default() {
        assert_eq!(
            eval(r#"SWITCH(99,1,"one",2,"two","other")"#),
            CellValue::String("other".to_string())
        );
    }

    #[test]
    fn test_switch_no_match_no_default() {
        assert_eq!(
            eval(r#"SWITCH(99,1,"one",2,"two",3,"three")"#),
            CellValue::Error("#N/A".to_string())
        );
    }

    #[test]
    fn test_xor_odd_true() {
        assert_eq!(eval("XOR(TRUE,FALSE,TRUE,TRUE)"), CellValue::Bool(true));
    }

    #[test]
    fn test_xor_even_true() {
        assert_eq!(eval("XOR(TRUE,TRUE)"), CellValue::Bool(false));
    }
}
