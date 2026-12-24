//! Text formula functions: CONCAT, FIND, SEARCH, SUBSTITUTE, REPLACE, REPT, EXACT, T, PROPER.

use crate::cell::CellValue;
use crate::error::{Error, Result};
use crate::formula::ast::Expr;
use crate::formula::eval::{coerce_to_string, Evaluator};
use crate::formula::functions::conversion::{checked_trunc_count, snapped_floor};
use crate::formula::functions::{
    check_arg_count, check_text_bytes, error_value, eval_text_arg, finished_text, range_arg, utf16,
    wildcard_search,
};

/// Evaluate a text argument, returning its error value from the caller.
macro_rules! text_arg {
    ($expr:expr, $ctx:expr) => {
        match eval_text_arg($expr, $ctx)? {
            Ok(text) => text,
            Err(error) => return Ok(error),
        }
    };
}

/// Largest REPLACE start position or length Excel accepts.
const REPLACE_MAX_ARGUMENT: usize = 32_767;

/// CONCAT(text1, \[text2\], ...) - concatenates multiple values; a range
/// gives each of its cells in row-major order, a blank cell as "".
pub fn fn_concat(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("CONCAT", args, 1, 255)?;
    let mut result = String::new();
    let mut length = 0_usize;
    // Tells whether there is room for more. The rest is only read for its errors.
    let mut add = |ctx: &Evaluator, text: &str| -> Result<bool> {
        length = length.saturating_add(utf16::units(text));
        let fits = length <= utf16::MAX_UNITS;
        if fits {
            check_text_bytes(ctx, result.len().saturating_add(text.len()))?;
            result.push_str(text);
        }
        Ok(fits)
    };
    for arg in args {
        let resolved = ctx.resolve_index(arg)?;
        let arg = resolved.as_deref().unwrap_or(arg);
        if matches!(arg, Expr::Range { .. } | Expr::Array(_)) {
            let view = range_arg(arg, ctx)?;
            if let Some(error) = view.distinct_values().find_map(error_value) {
                return Ok(error);
            }
            for (_, value) in view.non_empty() {
                if !add(ctx, &coerce_to_string(value))? {
                    break;
                }
            }
            continue;
        }
        let text = text_arg!(arg, ctx);
        add(ctx, &text)?;
    }
    Ok(if length > utf16::MAX_UNITS {
        CellValue::Error("#VALUE!".to_string())
    } else {
        CellValue::String(result)
    })
}

/// FIND(find_text, within_text, \[start_num\]) - case-sensitive search.
pub fn fn_find(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("FIND", args, 2, 3)?;
    let find_text = text_arg!(&args[0], ctx);
    let within_text = text_arg!(&args[1], ctx);
    let start_value = if args.len() > 2 {
        ctx.eval_number(&args[2])?
    } else {
        1.0
    };
    let Some(start_num) = checked_trunc_count(snapped_floor(start_value)) else {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    };
    if start_num < 1 || start_num > utf16::units(&within_text).saturating_add(1) {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    }
    if find_text.is_empty() {
        return Ok(CellValue::Number(start_num as f64));
    }
    let start = utf16::position(&within_text, start_num - 1);
    match within_text[start.byte..].find(&find_text) {
        Some(offset) => {
            let before = utf16::units(&within_text[..start.byte + offset]);
            Ok(CellValue::Number((before + 1) as f64))
        }
        None => Ok(CellValue::Error("#VALUE!".to_string())),
    }
}

/// SEARCH(find_text, within_text, \[start_num\]) - case-insensitive search with wildcards.
pub fn fn_search(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("SEARCH", args, 2, 3)?;
    let find_text = text_arg!(&args[0], ctx);
    let within_text = text_arg!(&args[1], ctx);
    let start_value = if args.len() > 2 {
        ctx.eval_number(&args[2])?
    } else {
        1.0
    };
    let Some(start_num) = checked_trunc_count(snapped_floor(start_value)) else {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    };
    // Not even an empty text is found after the last character.
    if start_num < 1 || start_num > utf16::units(&within_text) {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    }
    let start = utf16::position(&within_text, start_num - 1);
    let search_in = &within_text[start.byte..];
    match wildcard_search(search_in, start.is_second, &find_text, ctx)? {
        Some(offset) => Ok(CellValue::Number((offset + start_num) as f64)),
        None => Ok(CellValue::Error("#VALUE!".to_string())),
    }
}

/// SUBSTITUTE(text, old_text, new_text, \[instance_num\]) - replaces occurrences.
pub fn fn_substitute(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("SUBSTITUTE", args, 3, 4)?;
    let text = text_arg!(&args[0], ctx);
    let old_text = text_arg!(&args[1], ctx);
    let new_text = text_arg!(&args[2], ctx);
    if old_text.is_empty() {
        return Ok(CellValue::String(text));
    }
    if args.len() > 3 {
        let instance_value = ctx.eval_number(&args[3])?;
        let Some(instance_num) = checked_trunc_count(snapped_floor(instance_value)) else {
            return Ok(CellValue::Error("#VALUE!".to_string()));
        };
        // The largest 32-bit integer is an error in Excel, 65,536 is not.
        if instance_num < 1 || instance_num >= i32::MAX as usize {
            return Ok(CellValue::Error("#VALUE!".to_string()));
        }
        let occurrence = text.match_indices(&old_text).nth(instance_num - 1);
        let replacement_count = usize::from(occurrence.is_some());
        let Some(output_len) = substituted_len(&text, &old_text, &new_text, replacement_count)
        else {
            return Ok(CellValue::Error("#VALUE!".to_string()));
        };
        ctx.check_output_bytes(u64::try_from(output_len).unwrap_or(u64::MAX))?;
        let Some((position, _)) = occurrence else {
            return Ok(CellValue::String(text));
        };
        let mut result = String::new();
        result
            .try_reserve_exact(output_len)
            .map_err(|_| Error::Internal("substitute allocation failed".to_string()))?;
        result.push_str(&text[..position]);
        result.push_str(&new_text);
        result.push_str(&text[position + old_text.len()..]);
        Ok(CellValue::String(result))
    } else {
        let replacement_count = text.match_indices(&old_text).count();
        let Some(output_len) = substituted_len(&text, &old_text, &new_text, replacement_count)
        else {
            return Ok(CellValue::Error("#VALUE!".to_string()));
        };
        ctx.check_output_bytes(u64::try_from(output_len).unwrap_or(u64::MAX))?;
        let mut result = String::new();
        result
            .try_reserve_exact(output_len)
            .map_err(|_| Error::Internal("substitute allocation failed".to_string()))?;
        let mut copied_until = 0;
        for (position, matched) in text.match_indices(&old_text) {
            result.push_str(&text[copied_until..position]);
            result.push_str(&new_text);
            copied_until = position + matched.len();
        }
        result.push_str(&text[copied_until..]);
        Ok(CellValue::String(result))
    }
}

/// `text` as a value, or #VALUE! when it is longer than a value can be.
fn text_value(text: String) -> CellValue {
    if utf16::is_too_long(&text) {
        CellValue::Error("#VALUE!".to_string())
    } else {
        CellValue::String(text)
    }
}

/// The bytes of `text` after `count` replacements of `old` by `new`, or `None`
/// when the result is too long for a value.
fn substituted_len(text: &str, old: &str, new: &str, count: usize) -> Option<usize> {
    let units = checked_substitute_output_len(
        utf16::units(text),
        utf16::units(old),
        utf16::units(new),
        count,
    );
    units.filter(|&units| units <= utf16::MAX_UNITS)?;
    checked_substitute_output_len(text.len(), old.len(), new.len(), count)
}

fn checked_substitute_output_len(
    text_len: usize,
    old_len: usize,
    new_len: usize,
    replacement_count: usize,
) -> Option<usize> {
    let removed = old_len.checked_mul(replacement_count)?;
    let added = new_len.checked_mul(replacement_count)?;
    text_len.checked_sub(removed)?.checked_add(added)
}

/// REPLACE(old_text, start_num, num_chars, new_text) - replaces by position.
///
/// Both numbers are rounded down by `snapped_floor`. A start outside 1..=32767
/// or a length outside 0..=32767 returns `#VALUE!`, as in Excel.
pub fn fn_replace(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("REPLACE", args, 4, 4)?;
    let old_text = text_arg!(&args[0], ctx);
    let start_value = ctx.eval_number(&args[1])?;
    let count_value = ctx.eval_number(&args[2])?;
    let new_text = text_arg!(&args[3], ctx);
    let (Some(start_num), Some(num_chars)) = (
        checked_trunc_count(snapped_floor(start_value)),
        checked_trunc_count(snapped_floor(count_value)),
    ) else {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    };
    if !(1..=REPLACE_MAX_ARGUMENT).contains(&start_num) || num_chars > REPLACE_MAX_ARGUMENT {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    }
    let start = start_num - 1;
    let after = start.saturating_add(num_chars);
    let (Some(prefix), Some(suffix)) = (
        utf16::slice(&old_text, 0, start),
        utf16::slice(&old_text, after, usize::MAX),
    ) else {
        return Err(ctx.cannot_calculate("a text cut inside a character"));
    };
    let kept = prefix.len().saturating_add(suffix.len());
    check_text_bytes(ctx, kept.saturating_add(new_text.len()))?;
    Ok(text_value([prefix, &new_text, suffix].concat()))
}

/// REPT(text, number_times) - repeats text.
pub fn fn_rept(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("REPT", args, 2, 2)?;
    let text = text_arg!(&args[0], ctx);
    let times_value = ctx.eval_number(&args[1])?;
    let Some(times) = checked_trunc_count(times_value) else {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    };
    if utf16::units(&text)
        .checked_mul(times)
        .is_none_or(|length| length > utf16::MAX_UNITS)
    {
        return Ok(CellValue::Error("#VALUE!".to_string()));
    }
    check_text_bytes(ctx, text.len().saturating_mul(times))?;
    Ok(CellValue::String(text.repeat(times)))
}

/// EXACT(text1, text2) - case-sensitive comparison.
pub fn fn_exact(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("EXACT", args, 2, 2)?;
    let text1 = text_arg!(&args[0], ctx);
    let text2 = text_arg!(&args[1], ctx);
    Ok(CellValue::Bool(text1 == text2))
}

/// T(value) - returns text if value is text, empty string otherwise.
pub fn fn_t(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("T", args, 1, 1)?;
    let v = ctx.eval_expr(&args[0])?;
    match v {
        CellValue::String(s) => Ok(CellValue::String(s)),
        CellValue::Error(_) => Ok(v),
        _ => Ok(CellValue::String(String::new())),
    }
}

/// PROPER(text) - capitalizes first letter of each word.
pub fn fn_proper(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("PROPER", args, 1, 1)?;
    let text = text_arg!(&args[0], ctx);
    let mut result = String::with_capacity(text.len());
    let mut capitalize_next = true;
    for ch in text.chars() {
        if ch.is_alphabetic() {
            if capitalize_next {
                result.extend(ch.to_uppercase());
                capitalize_next = false;
            } else {
                result.extend(ch.to_lowercase());
            }
        } else {
            result.push(ch);
            capitalize_next = true;
        }
    }
    finished_text(ctx, result)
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
    fn test_concat() {
        assert_eq!(
            eval(r#"CONCAT("Hello"," ","World")"#),
            CellValue::String("Hello World".to_string())
        );
    }

    #[test]
    fn test_find_basic() {
        assert_eq!(eval(r#"FIND("B","ABCABC")"#), CellValue::Number(2.0));
    }

    #[test]
    fn test_find_start_num() {
        assert_eq!(eval(r#"FIND("B","ABCABC",3)"#), CellValue::Number(5.0));
    }

    #[test]
    fn test_find_uses_character_positions_for_multibyte_text() {
        assert_eq!(eval(r#"FIND("나","가나다",2)"#), CellValue::Number(2.0));
    }

    #[test]
    fn test_find_not_found() {
        assert_eq!(
            eval(r#"FIND("Z","ABCABC")"#),
            CellValue::Error("#VALUE!".to_string())
        );
    }

    #[test]
    fn test_search_case_insensitive() {
        assert_eq!(eval(r#"SEARCH("b","ABCABC")"#), CellValue::Number(2.0));
    }

    #[test]
    fn test_search_wildcard() {
        assert_eq!(eval(r#"SEARCH("A*C","ABCABC")"#), CellValue::Number(1.0));
        assert_eq!(eval(r#"SEARCH("*","ABC",3)"#), CellValue::Number(3.0));
        let error = CellValue::Error("#VALUE!".to_string());
        assert_eq!(eval(r#"SEARCH("*","ABC",4)"#), error);
    }

    #[test]
    fn test_search_uses_character_positions_for_multibyte_text() {
        assert_eq!(eval(r#"SEARCH("나","가나다",2)"#), CellValue::Number(2.0));
    }

    #[test]
    fn test_substitute_all() {
        assert_eq!(
            eval(r#"SUBSTITUTE("aabbcc","b","X")"#),
            CellValue::String("aaXXcc".to_string())
        );
    }

    #[test]
    fn test_substitute_instance() {
        assert_eq!(
            eval(r#"SUBSTITUTE("aabbcc","b","X",2)"#),
            CellValue::String("aabXcc".to_string())
        );
    }

    #[test]
    fn substitute_output_length_detects_integer_overflow() {
        assert_eq!(
            checked_substitute_output_len(usize::MAX, 1, usize::MAX, 2),
            None
        );
    }

    #[test]
    fn test_replace() {
        assert_eq!(
            eval(r#"REPLACE("ABCDEF",3,2,"XY")"#),
            CellValue::String("ABXYEF".to_string())
        );
    }

    #[test]
    fn test_rept() {
        assert_eq!(
            eval(r#"REPT("AB",3)"#),
            CellValue::String("ABABAB".to_string())
        );
    }

    #[test]
    fn test_rept_rejects_results_over_excel_character_limit() {
        assert_eq!(
            eval(r#"REPT("AB",16384)"#),
            CellValue::Error("#VALUE!".to_string())
        );
    }

    #[test]
    fn test_exact_true() {
        assert_eq!(eval(r#"EXACT("ABC","ABC")"#), CellValue::Bool(true));
    }

    #[test]
    fn test_exact_false_case() {
        assert_eq!(eval(r#"EXACT("ABC","abc")"#), CellValue::Bool(false));
    }

    #[test]
    fn test_t_with_text() {
        assert_eq!(
            eval(r#"T("hello")"#),
            CellValue::String("hello".to_string())
        );
    }

    #[test]
    fn test_t_with_number() {
        assert_eq!(eval("T(42)"), CellValue::String(String::new()));
    }

    #[test]
    fn test_proper() {
        assert_eq!(
            eval(r#"PROPER("hello world")"#),
            CellValue::String("Hello World".to_string())
        );
    }
}
