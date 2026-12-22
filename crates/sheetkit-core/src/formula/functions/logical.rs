//! Logical formula functions: TRUE, FALSE, IFERROR, IFNA, IFS, SWITCH, XOR.

use crate::cell::CellValue;
use crate::error::{Error, Result};
use crate::formula::ast::Expr;
use crate::formula::eval::{coerce_to_bool, compare_values, Evaluator};
use crate::formula::functions::{check_arg_count, FlatArgs};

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
        if compare_values(&expr_val, &case_val).is_eq() {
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

/// XOR(logical1, \[logical2\], ...) - returns TRUE if an odd number of arguments are TRUE.
pub fn fn_xor(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("XOR", args, 1, 255)?;
    let values = FlatArgs::read(args, ctx)?;
    if !values.holds_value() {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    }
    let mut true_count = 0u32;
    for v in values.values() {
        if coerce_to_bool(v)? {
            true_count += 1;
        }
    }
    Ok(CellValue::Bool(
        !true_count.is_multiple_of(2) && true_count > 0,
    ))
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
