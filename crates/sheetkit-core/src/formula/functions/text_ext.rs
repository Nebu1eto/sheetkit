//! Text functions beyond the basic ones: TEXTJOIN, CHAR, FIXED, and others.

use std::borrow::Cow;

use crate::cell::CellValue;
use crate::error::{Error, Result};
use crate::formula::ast::Expr;
use crate::formula::eval::{coerce_to_bool, coerce_to_string, Evaluator, RangeView};
use crate::formula::eval::{ErrorArguments, EMPTY_CELL};
use crate::formula::functions::conversion::{snapped_floor, snapped_trunc, text_number};
use crate::formula::functions::table::{gives_array, repeats, takes, Builtin, Parameter, Unions};
use crate::formula::functions::{
    check_arg_count, check_text_bytes, error_code, error_value, finished_text, is_empty_text,
    range_arg,
};
use crate::formula::value::{Mode, Operand, Value as FormulaValue};
use crate::utils::constants::{MAX_COLUMNS, MAX_ROWS};

/// The most UTF-16 units of a text in Excel.
const MAX_TEXT_UNITS: usize = 32_767;
/// The most characters that FIXED gives.
const MAX_FIXED_LEN: usize = 255;
/// The most decimals that FIXED takes.
const MAX_FIXED_DECIMALS: f64 = 127.0;
/// The significant digits of a number in Excel.
const DIGITS: usize = 15;
/// The powers of ten of the first digit of a number that Excel reads.
const POWERS: std::ops::RangeInclusive<i64> = -309..=307;

/// The function `name` of this family, given in uppercase and without a
/// prefix.
pub(super) fn lookup(name: &str) -> Option<Builtin> {
    use Parameter::{Array, Cells, Stops, Value, Whole};
    Some(match name {
        "ARRAYTOTEXT" => takes(fn_arraytotext, &[Array, Value]),
        "BAHTTEXT" => takes(fn_bahttext, &[Value]),
        "CHAR" => takes(fn_char, &[Value]),
        "CLEAN" => takes(fn_clean, &[Value]),
        "CODE" => takes(fn_code, &[Value]),
        "FIXED" => takes(fn_fixed, &[Value, Value, Value]),
        "NUMBERVALUE" => takes(fn_numbervalue, &[Value, Value, Value]),
        "TEXTAFTER" => takes(fn_textafter, &[Value, Whole, Value, Value, Value, Value]),
        "TEXTBEFORE" => takes(fn_textbefore, &[Value, Whole, Value, Value, Value, Value]),
        "TEXTJOIN" => {
            repeats(fn_textjoin, &[Cells, Value], &[Cells]).unions(Unions::Error("#VALUE!"))
        }
        "TEXTSPLIT" => gives_array(textsplit_value, &[], &[Stops]).lazy(textsplit_value),
        "UNICHAR" => takes(fn_unichar, &[Value]),
        "UNICODE" => takes(fn_unicode, &[Value]),
        "VALUETOTEXT" => takes(fn_valuetotext, &[Value, Value]).errors(ErrorArguments::Receive),
        _ => return None,
    })
}

/// The failure that becomes the error value `code`.
fn failure(code: &str) -> Error {
    Error::FormulaError(code.to_string())
}

/// The failure that becomes #VALUE!.
fn value_error() -> Error {
    failure("#VALUE!")
}

/// `value`, or a failure when it is an error value.
fn checked(value: CellValue) -> Result<CellValue> {
    match error_value(&value) {
        Some(error) => Err(failure(&coerce_to_string(&error))),
        None => Ok(value),
    }
}

/// The text of the argument `arg`.
fn text_of(arg: &Expr, ctx: &mut Evaluator) -> Result<String> {
    checked(ctx.eval_expr(arg)?).map(|value| coerce_to_string(&value))
}

/// The argument at `index` unless it is left out or empty between commas.
fn given(args: &[Expr], index: usize) -> Option<&Expr> {
    args.get(index).filter(|arg| !matches!(arg, Expr::Missing))
}

/// The number of the argument at `index`, or `default` when none is given.
fn number_or(args: &[Expr], index: usize, default: f64, ctx: &mut Evaluator) -> Result<f64> {
    given(args, index).map_or(Ok(default), |arg| ctx.eval_number(arg))
}

/// The truth of `number` as 0 or 1, or #VALUE! for other numbers.
fn zero_or_one(number: f64) -> Result<bool> {
    if number == 0.0 || number == 1.0 {
        Ok(number == 1.0)
    } else {
        Err(value_error())
    }
}

/// The length of `text` as Excel counts it.
fn units(text: &str) -> usize {
    text.encode_utf16().count()
}

/// `text` as a result, or #VALUE! when it is too long for a cell.
fn cell_text(ctx: &Evaluator, text: String) -> Result<CellValue> {
    if units(&text) > MAX_TEXT_UNITS {
        return Err(value_error());
    }
    finished_text(ctx, text)
}

// -- Characters --

/// The characters of the codes 128 to 159 in Windows-1252. The codes 129, 141,
/// 143, 144, and 157 have none there and stand for the control character with
/// the same code point.
const WINDOWS_1252: [char; 32] = [
    '€', '\u{81}', '‚', 'ƒ', '„', '…', '†', '‡', 'ˆ', '‰', 'Š', '‹', 'Œ', '\u{8d}', 'Ž', '\u{8f}',
    '\u{90}', '‘', '’', '“', '”', '•', '–', '—', '˜', '™', 'š', '›', 'œ', '\u{9d}', 'ž', 'Ÿ',
];

/// CHAR(number) - the character with a code from 1 to 255; the number is cut to
/// an integer.
///
/// Excel uses the character set of the computer above 127, Windows-1252 on
/// Western Windows and Mac Roman on a Mac. SheetKit always uses Windows-1252,
/// so that a workbook gives the same result everywhere. Its undefined codes
/// 129, 141, 143, 144, and 157 give the control characters U+0081, U+008D,
/// U+008F, U+0090, and U+009D, as Windows converts them.
fn fn_char(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("CHAR", args, 1, 1)?;
    let code = snapped_floor(ctx.eval_number(&args[0])?);
    if !(1.0..=255.0).contains(&code) {
        return Err(value_error());
    }
    let code = code as u8;
    let character = usize::from(code)
        .checked_sub(128)
        .and_then(|index| WINDOWS_1252.get(index))
        .copied()
        .unwrap_or(char::from(code));
    Ok(CellValue::String(character.to_string()))
}

/// CODE(text) - the code of the first character, the reverse of CHAR: in
/// Windows-1252 on every computer, with the control characters U+0081, U+008D,
/// U+008F, U+0090, and U+009D for the codes that are undefined there. The result
/// for a character that is not in the set is not known.
fn fn_code(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("CODE", args, 1, 1)?;
    let text = text_of(&args[0], ctx)?;
    let character = text.chars().next().ok_or_else(value_error)?;
    let code = match u32::from(character) {
        code @ (0..=127 | 160..=255) => Some(code),
        _ => (128..)
            .zip(WINDOWS_1252)
            .find(|&(_, listed)| listed == character)
            .map(|(code, _)| code),
    };
    // The code depends on the language of the computer that Excel runs on.
    let code = code.ok_or_else(|| {
        ctx.cannot_calculate("the CODE of a character that Windows-1252 does not have")
    })?;
    Ok(CellValue::Number(f64::from(code)))
}

/// UNICHAR(number) - the character with a code point, which is cut to an
/// integer. Surrogates and noncharacters are #N/A, other numbers that are no
/// code point #VALUE!.
fn fn_unichar(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("UNICHAR", args, 1, 1)?;
    let number = ctx.eval_number(&args[0])?.trunc();
    if !(1.0..=1_114_111.0).contains(&number) {
        return Err(value_error());
    }
    let code = number as u32;
    if (0xfdd0..=0xfdef).contains(&code) || code & 0xfffe == 0xfffe {
        return Err(failure("#N/A"));
    }
    let character = char::from_u32(code).ok_or_else(|| failure("#N/A"))?;
    Ok(CellValue::String(character.to_string()))
}

/// UNICODE(text) - the code point of the first character.
fn fn_unicode(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("UNICODE", args, 1, 1)?;
    let text = text_of(&args[0], ctx)?;
    let character = text.chars().next().ok_or_else(value_error)?;
    Ok(CellValue::Number(f64::from(u32::from(character))))
}

/// CLEAN(text) - the text without the control characters U+0001 to U+001F and
/// U+0080 to U+009F. U+007F stays.
fn fn_clean(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("CLEAN", args, 1, 1)?;
    let mut text = text_of(&args[0], ctx)?;
    text.retain(|c| c == '\u{7f}' || !c.is_control());
    finished_text(ctx, text)
}

// -- Numbers as text --

/// The digits of `number` without its sign, before and after the decimal point,
/// rounded half up to `decimals` decimals. Digits after the 15th significant one
/// are zeros.
fn rounded_digits(number: f64, decimals: i32) -> (Vec<u8>, Vec<u8>) {
    let scientific = format!("{:.*e}", DIGITS - 1, number.abs());
    let (mantissa, power) = scientific.split_once('e').unwrap_or((&scientific, "0"));
    let mut power: i32 = power.parse().unwrap_or(0);
    let mut digits: Vec<u8> = mantissa
        .bytes()
        .filter(u8::is_ascii_digit)
        .map(|digit| digit - b'0')
        .collect();
    match usize::try_from(power.saturating_add(1).saturating_add(decimals)) {
        Err(_) => digits.clear(),
        Ok(kept) => {
            let is_up = digits.get(kept).is_some_and(|&digit| digit >= 5);
            digits.truncate(kept);
            if is_up {
                while digits.last() == Some(&9) {
                    digits.pop();
                }
                match digits.last_mut() {
                    Some(digit) => *digit += 1,
                    None => {
                        digits.push(1);
                        power = power.saturating_add(1);
                    }
                }
            }
        }
    }
    if digits.is_empty() {
        power = 0;
    }
    let digit_at = |place: i32| {
        usize::try_from(power - place)
            .ok()
            .and_then(|index| digits.get(index))
            .copied()
            .unwrap_or(0)
    };
    let whole = (0..=power.max(0)).rev().map(digit_at).collect();
    let fraction = (1..=decimals).map(|place| digit_at(-place)).collect();
    (whole, fraction)
}

/// FIXED(number, \[decimals\], \[no_commas\]) - the number as text, rounded to
/// 2 or the given decimals, with a comma before every three digits unless
/// `no_commas` is true. A blank cell stands for 0 decimals. A text of more than
/// 255 characters is #VALUE!.
fn fn_fixed(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("FIXED", args, 1, 3)?;
    let number = ctx.eval_number(&args[0])?;
    let decimals = snapped_trunc(number_or(args, 1, 2.0, ctx)?);
    let has_commas = match given(args, 2) {
        Some(arg) => !coerce_to_bool(&ctx.eval_expr(arg)?)?,
        None => true,
    };
    if decimals > MAX_FIXED_DECIMALS {
        return Err(value_error());
    }
    let (whole, fraction) = rounded_digits(number, decimals.max(-400.0) as i32);
    let mut text = String::new();
    if number < 0.0 && whole.iter().chain(&fraction).any(|&digit| digit > 0) {
        text.push('-');
    }
    for (index, &digit) in whole.iter().enumerate() {
        if has_commas && index > 0 && (whole.len() - index).is_multiple_of(3) {
            text.push(',');
        }
        text.push(char::from(b'0' + digit));
    }
    if !fraction.is_empty() {
        text.push('.');
        text.extend(fraction.iter().map(|&digit| char::from(b'0' + digit)));
    }
    if text.len() > MAX_FIXED_LEN {
        return Err(value_error());
    }
    finished_text(ctx, text)
}

/// Appends the Thai words for `digits` to `text`, nothing for zeros.
fn push_thai_number(digits: &[u8], text: &mut String) {
    const NAMES: [&str; 10] = [
        "",
        "หนึ่ง",
        "สอง",
        "สาม",
        "สี่",
        "ห้า",
        "หก",
        "เจ็ด",
        "แปด",
        "เก้า",
    ];
    const PLACES: [&str; 6] = ["", "สิบ", "ร้อย", "พัน", "หมื่น", "แสน"];
    let mut is_first = true;
    for (index, &digit) in digits.iter().enumerate() {
        let place = digits.len() - 1 - index;
        if digit > 0 {
            text.push_str(match (place % 6, digit) {
                (0, 1) if !is_first => "เอ็ด",
                (1, 1) => "",
                (1, 2) => "ยี่",
                _ => NAMES[usize::from(digit % 10)],
            });
            text.push_str(PLACES[place % 6]);
            is_first = false;
        }
        if place > 0 && place.is_multiple_of(6) {
            text.push_str("ล้าน");
        }
    }
}

/// BAHTTEXT(number) - the amount in Thai words, rounded to a hundredth of a
/// baht.
fn fn_bahttext(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("BAHTTEXT", args, 1, 1)?;
    let number = ctx.eval_number(&args[0])?;
    let (baht, satang) = rounded_digits(number, 2);
    let has_baht = baht.iter().any(|&digit| digit > 0);
    let has_satang = satang.iter().any(|&digit| digit > 0);
    let mut text = String::new();
    if number < 0.0 {
        text.push_str("ลบ");
    }
    if has_baht {
        push_thai_number(&baht, &mut text);
    } else if !has_satang {
        text.push_str("ศูนย์");
    }
    if has_baht || !has_satang {
        text.push_str("บาท");
    }
    if has_satang {
        push_thai_number(&satang, &mut text);
        text.push_str("สตางค์");
    } else {
        text.push_str("ถ้วน");
    }
    finished_text(ctx, text)
}

// -- Text as number --

/// The first character of the separator argument `arg`.
fn separator(arg: &Expr, ctx: &mut Evaluator) -> Result<char> {
    text_of(arg, ctx)?.chars().next().ok_or_else(value_error)
}

/// NUMBERVALUE(text, \[decimal_separator\], \[group_separator\]) - the number
/// that the text spells with these separators.
///
/// Of a separator only the first character counts. White space and every group
/// separator before the first decimal separator are dropped, and each `%` at
/// the end divides by 100. Without separators the decimal one is a point, and
/// the group separator is a comma, or a point after a decimal comma; Excel takes
/// those of the computer. What is left is read as in VALUE, also dates and
/// times, in the forms that SheetKit reads on every computer.
fn fn_numbervalue(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("NUMBERVALUE", args, 1, 3)?;
    let value = checked(ctx.eval_expr(&args[0])?)?;
    let decimal = args.get(1).map_or(Ok('.'), |arg| separator(arg, ctx))?;
    let group = match args.get(2) {
        Some(arg) => separator(arg, ctx)?,
        None if decimal == ',' => '.',
        None => ',',
    };
    if decimal == group || matches!(value, CellValue::Bool(_)) {
        return Err(value_error());
    }
    let mut text = coerce_to_string(&value);
    text.retain(|c| !matches!(c, ' ' | '\t' | '\n' | '\r'));
    // Excel compares UTF-16 units, so a character of two never separates.
    let is = |c: char, separator: char| c == separator && c.len_utf16() == 1;
    let whole_end = text.find(|c| is(c, decimal)).unwrap_or(text.len());
    let (whole, rest) = text.split_at(whole_end);
    if rest.contains(|c| is(c, group)) {
        return Err(value_error());
    }
    let plain: String = whole
        .chars()
        .filter(|&c| !is(c, group))
        .chain(rest.chars().map(|c| if is(c, decimal) { '.' } else { c }))
        .collect();
    let body = plain.trim_end_matches('%');
    if body.is_empty() {
        return Ok(CellValue::Number(0.0));
    }
    let mut number = spelled_number(body, ctx).ok_or_else(value_error)?;
    for _ in body.len()..plain.len() {
        number /= 100.0;
    }
    if number == 0.0 || number.is_subnormal() {
        number = 0.0;
    }
    Ok(CellValue::Number(number))
}

/// The number that `text`, which has no spaces, spells.
fn spelled_number(text: &str, ctx: &Evaluator) -> Option<f64> {
    let text = excel_digits(text)?;
    text_number(&text, ctx.date_system()).or_else(|| {
        // A date such as 2Jan2024, which lost its spaces.
        let month = text.find(|c: char| c.is_ascii_alphabetic())?;
        let year = month + 3;
        let (day, month, year) = (
            text.get(..month)?,
            text.get(month..year)?,
            text.get(year..)?,
        );
        text_number(&format!("{day} {month} {year}"), ctx.date_system())
    })
}

/// `text` with zeros for the digits after the 15th significant one, or `None`
/// when it is a number whose power of ten Excel does not read. Text that is no
/// number stays as it is.
fn excel_digits(text: &str) -> Option<Cow<'_, str>> {
    let end = text.find(['e', 'E']).unwrap_or(text.len());
    let (mantissa, rest) = text.split_at(end);
    let is_numeric = |c: char| c.is_ascii_digit() || matches!(c, '.' | ',' | '(' | '+' | '-' | '%');
    let exponent = rest.get(1..).unwrap_or("0").trim_end_matches([')', '%']);
    let exponent_digits = exponent.strip_prefix(['+', '-']).unwrap_or(exponent);
    let mantissa_numbers = mantissa.trim_end_matches(')');
    if !mantissa_numbers.chars().all(is_numeric)
        || !mantissa.contains(|c: char| c.is_ascii_digit())
        || exponent_digits.is_empty()
        || !exponent_digits.bytes().all(|byte| byte.is_ascii_digit())
    {
        return Some(Cow::Borrowed(text));
    }
    let whole = mantissa.split('.').next().unwrap_or(mantissa);
    let mut place = whole.bytes().filter(u8::is_ascii_digit).count() as i64;
    let mut first_place = None;
    let mut significant = 0;
    let mut cut = String::with_capacity(text.len());
    for c in mantissa.chars() {
        let mut kept = c;
        if c.is_ascii_digit() {
            place -= 1;
            if c != '0' && first_place.is_none() {
                first_place = Some(place);
            }
            significant += usize::from(first_place.is_some());
            if significant > DIGITS {
                kept = '0';
            }
        }
        cut.push(kept);
    }
    // Excel takes the power of a zero as one less.
    let power = exponent
        .parse::<i64>()
        .ok()?
        .checked_add(first_place.unwrap_or(-1))?;
    if !POWERS.contains(&power) {
        return None;
    }
    cut.push_str(rest);
    Some(Cow::Owned(cut))
}

// -- Delimiters --

/// `c` in lowercase as TEXTAFTER compares it; `next` is the character after it.
///
/// A capital sigma is the final small one unless a letter follows, and the
/// capitals that Excel's LOWER keeps stay as they are.
fn lowercase(c: char, next: Option<char>) -> char {
    match c {
        'Σ' if next.is_some_and(char::is_alphabetic) => 'σ',
        'Σ' => 'ς',
        'İ' => 'i',
        'ẞ' | '\u{2126}' | '\u{212a}' | '\u{212b}' => c,
        _ => {
            let mut mapped = c.to_lowercase();
            match (mapped.next(), mapped.next()) {
                (Some(mapped), None) => mapped,
                _ => c,
            }
        }
    }
}

/// The characters of `text` as they are compared.
fn compared(text: &str, ignores_case: bool) -> Vec<char> {
    if !ignores_case {
        return text.chars().collect();
    }
    let next = text.chars().skip(1).map(Some).chain([None]);
    text.chars()
        .zip(next)
        .map(|(c, next)| lowercase(c, next))
        .collect()
}

/// The texts at which a function divides another one.
struct Delimiters {
    /// The delimiters that have characters.
    texts: Vec<String>,
    /// Whether one of them is empty.
    has_empty: bool,
}

impl Delimiters {
    /// The delimiters in `view`, or the first error value in it. Charges their texts,
    /// which are copied.
    fn of(view: &RangeView, ctx: &Evaluator) -> Result<Self> {
        let mut delimiters = Self {
            texts: Vec::new(),
            has_empty: view.non_empty_count() < view.len(),
        };
        // The same delimiter another time changes nothing.
        for value in view.distinct_values() {
            let text = coerce_to_string(&checked(ctx.charge_output(value.clone())?)?);
            if text.is_empty() {
                delimiters.has_empty = true;
            } else {
                delimiters.texts.push(text);
            }
        }
        Ok(delimiters)
    }

    /// The delimiters that the argument `arg` gives: every element of an array,
    /// and one cell of a range.
    fn of_argument(arg: &Expr, ctx: &mut Evaluator) -> Result<Self> {
        match arg {
            Expr::Array(array) => {
                let view = ctx.read_array(array)?;
                Self::of(&view, ctx)
            }
            arg => {
                let view = RangeView::single(ctx.eval_expr(arg)?);
                Self::of(&view, ctx)
            }
        }
    }

    /// The characters to compare, the longest delimiter first. Charges the work
    /// of looking for each one at every place of `text`.
    fn prepared(&self, text: &str, ignores_case: bool, ctx: &Evaluator) -> Result<Vec<Vec<char>>> {
        // A character of the text has up to four bytes, and one of another length can
        // be equal to it. Longer delimiters are found nowhere.
        let longest = text.len().saturating_mul(4);
        let texts = || self.texts.iter().filter(|text| text.len() <= longest);
        let bytes = texts().fold(self.texts.len() as u64, |sum, text| {
            sum.saturating_add(text.len() as u64)
        });
        ctx.charge_match_work(bytes.saturating_mul(text.len() as u64 + 1))?;
        let mut prepared: Vec<_> = texts().map(|text| compared(text, ignores_case)).collect();
        prepared.sort_by_key(|delimiter| std::cmp::Reverse(delimiter.len()));
        Ok(prepared)
    }
}

/// The length of the longest one of `delimiters` at `position` of `text`.
fn delimiter_at(text: &[char], position: usize, delimiters: &[Vec<char>]) -> Option<usize> {
    let rest = text.get(position..)?;
    delimiters
        .iter()
        .find(|delimiter| rest.starts_with(delimiter))
        .map(Vec::len)
}

/// The start and end of the delimiter number `instance` in `text`, counted from
/// the end of the text `from_end`. With `match_end` the end that the search
/// reaches counts as one more.
///
/// From the end, the next delimiter begins at least the length of the last one
/// before that one, and may reach into it.
fn find_instance(
    text: &[char],
    delimiters: &[Vec<char>],
    instance: f64,
    from_end: bool,
    match_end: bool,
) -> Option<(usize, usize)> {
    let mut count = 0.0;
    let mut position = if from_end {
        text.len().checked_sub(1)
    } else {
        Some(0)
    };
    while let Some(start) = position.filter(|&start| start < text.len()) {
        let length = delimiter_at(text, start, delimiters);
        if let Some(length) = length {
            count += 1.0;
            if count == instance {
                return Some((start, start + length));
            }
        }
        let step = length.unwrap_or(1);
        position = if from_end {
            start.checked_sub(step)
        } else {
            start.checked_add(step)
        };
    }
    let end = if from_end { 0 } else { text.len() };
    (match_end && count + 1.0 == instance).then_some((end, end))
}

/// TEXTAFTER(text, delimiter, \[instance_num\], \[match_mode\], \[match_end\],
/// \[if_not_found\]) - the text after a delimiter; see [`text_around`].
fn fn_textafter(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    text_around("TEXTAFTER", args, ctx, |text, (_, end)| text.get(end..))
}

/// TEXTBEFORE(text, delimiter, \[instance_num\], \[match_mode\],
/// \[match_end\], \[if_not_found\]) - the text before a delimiter; see
/// [`text_around`].
fn fn_textbefore(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    text_around("TEXTBEFORE", args, ctx, |text, (start, _)| {
        text.get(..start)
    })
}

/// Takes a part of a text, given where the delimiter begins and ends.
type Part = fn(&[char], (usize, usize)) -> Option<&[char]>;

/// The part that `part` takes of the text at the delimiter that is found.
///
/// Several delimiters may be given; the longest one at a place counts. The
/// instance is rounded down and counts from the end when it is negative; 0 and
/// more than the text has characters are #VALUE!. An empty delimiter is found at
/// once. The last argument is evaluated only when nothing is found, and is #N/A
/// when it is left out.
fn text_around(name: &str, args: &[Expr], ctx: &mut Evaluator, part: Part) -> Result<CellValue> {
    check_arg_count(name, args, 2, 6)?;
    let text = text_of(&args[0], ctx)?;
    let delimiters = Delimiters::of_argument(&args[1], ctx)?;
    let instance = snapped_floor(number_or(args, 2, 1.0, ctx)?);
    let match_mode = number_or(args, 3, 0.0, ctx)?.trunc();
    let match_end = number_or(args, 4, 0.0, ctx)?.trunc();
    let (ignores_case, match_end) = (zero_or_one(match_mode)?, zero_or_one(match_end)?);
    if instance == 0.0 {
        return Err(value_error());
    }
    let from_end = instance < 0.0;
    let characters: Vec<char> = text.chars().collect();
    let found = if delimiters.has_empty {
        let place = if from_end { characters.len() } else { 0 };
        Some((place, place))
    } else {
        if given(args, 2).is_some() && instance.abs() > units(&text) as f64 {
            return Err(value_error());
        }
        let prepared = delimiters.prepared(&text, ignores_case, ctx)?;
        let compared = compared(&text, ignores_case);
        find_instance(&compared, &prepared, instance.abs(), from_end, match_end)
            .filter(|_| !text.is_empty())
    };
    match (found, given(args, 5)) {
        (Some(place), _) => {
            let part = part(&characters, place).unwrap_or_default();
            finished_text(ctx, part.iter().collect())
        }
        (None, Some(arg)) => {
            let text = text_of(arg, ctx)?;
            finished_text(ctx, text)
        }
        (None, None) => Err(failure("#N/A")),
    }
}

/// How TEXTSPLIT divides a text.
struct Split {
    columns: Delimiters,
    rows: Delimiters,
    ignores_empty: bool,
    ignores_case: bool,
    pad: Operand,
}

/// TEXTSPLIT(text, col_delimiter, \[row_delimiter\], \[ignore_empty\],
/// \[match_mode\], \[pad_with\]) - an array of the parts of the text.
///
/// At a place where delimiters of both kinds begin, one between columns counts.
/// `pad_with`, #N/A when it is left out, fills the rows that are shorter than
/// others; an array in its place makes the result #VALUE!. An empty text, an
/// empty delimiter, and a result without parts are #VALUE! as well.
///
/// In an ordinary formula each argument gives one cell of a range, also inside
/// functions that take arrays, and only the delimiters use all cells that a function
/// selects. Of an array of texts the first one is divided; an array formula over
/// several cells gives the first part of each.
fn textsplit_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<FormulaValue> {
    check_arg_count("TEXTSPLIT", args, 2, 6)?;
    let inner = mode.of_branch();
    let text = match ctx.eval_operand(&args[0], mode.of_element())? {
        text @ Operand::Array(_) if mode == Mode::Cells => text,
        text => Operand::Scalar(checked(text.into_first())?),
    };
    let split = read_split(args, ctx, inner)?;
    match text {
        Operand::Scalar(text) => split_text(&coerce_to_string(&text), &split, ctx),
        texts => {
            let texts = [texts];
            ctx.fill_array(&texts, |ctx, row, column| {
                let text = texts[0].get(row, column).unwrap_or(&EMPTY_CELL);
                let text = coerce_to_string(&checked(text.clone())?);
                match split_text(&text, &split, ctx)? {
                    FormulaValue::Array(parts) => Ok(parts.into_first()),
                    _ => Err(value_error()),
                }
            })
        }
    }
}

/// Evaluates the arguments of TEXTSPLIT after the first one.
fn read_split(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Split> {
    let columns = split_delimiters(args, 1, ctx, mode)?;
    let rows = split_delimiters(args, 2, ctx, mode)?;
    let ignores_empty = match given(args, 3) {
        Some(arg) => coerce_to_bool(&ctx.eval_operand(arg, mode)?.into_first())?,
        None => false,
    };
    let match_mode = match given(args, 4) {
        Some(arg) => {
            let value = ctx.eval_operand(arg, mode)?.into_first();
            ctx.number(&value)?.trunc()
        }
        None => 0.0,
    };
    let pad = match args.get(5) {
        Some(arg) => ctx.eval_operand(arg, mode)?,
        None => Operand::Scalar(CellValue::Error("#N/A".to_string())),
    };
    let has_none = columns.texts.is_empty() && rows.texts.is_empty();
    if columns.has_empty || rows.has_empty || has_none {
        return Err(value_error());
    }
    Ok(Split {
        columns,
        rows,
        ignores_empty,
        ignores_case: zero_or_one(match_mode)?,
        pad,
    })
}

/// The delimiters that the argument of TEXTSPLIT at `index` gives, none when it
/// is left out.
fn split_delimiters(
    args: &[Expr],
    index: usize,
    ctx: &mut Evaluator,
    mode: Mode,
) -> Result<Delimiters> {
    let Some(arg) = given(args, index) else {
        return Ok(Delimiters {
            texts: Vec::new(),
            has_empty: false,
        });
    };
    match ctx.eval_operand(arg, mode)? {
        Operand::Array(array) => Delimiters::of(&RangeView::of_array(&array)?, ctx),
        Operand::Scalar(value) => Delimiters::of(&RangeView::single(value), ctx),
    }
}

/// The array of the parts of `text`.
fn split_text(text: &str, split: &Split, ctx: &mut Evaluator) -> Result<FormulaValue> {
    let Operand::Scalar(pad) = &split.pad else {
        return Err(value_error());
    };
    if text.is_empty() {
        return Err(value_error());
    }
    let columns = split.columns.prepared(text, split.ignores_case, ctx)?;
    let rows = split.rows.prepared(text, split.ignores_case, ctx)?;
    let compared = compared(text, split.ignores_case);
    let mut characters = text.chars();
    let mut parts: Vec<Vec<String>> = vec![Vec::new()];
    let mut part = String::new();
    let mut position = 0;
    let keeps = |part: &String| !(split.ignores_empty && part.is_empty());
    while position < compared.len() {
        let column = delimiter_at(&compared, position, &columns);
        let row = delimiter_at(&compared, position, &rows).filter(|_| column.is_none());
        let Some(length) = column.or(row) else {
            part.extend(characters.next());
            position += 1;
            continue;
        };
        let finished = Some(std::mem::take(&mut part)).filter(keeps);
        if let Some(last) = parts.last_mut() {
            last.extend(finished);
        }
        if row.is_some() {
            parts.push(Vec::new());
        }
        characters.nth(length - 1);
        position += length;
    }
    if let Some(last) = parts.last_mut() {
        last.extend(Some(part).filter(keeps));
    }
    parts.retain(|row| !row.is_empty());
    let width = parts.iter().map(Vec::len).max().ok_or_else(value_error)?;
    if width > MAX_COLUMNS as usize || parts.len() > MAX_ROWS as usize {
        return Err(value_error());
    }
    let mut array = ctx.new_array(parts.len(), parts.len(), width)?;
    for row in parts {
        let mut row = row.into_iter();
        for _ in 0..width {
            array.push(ctx.charge_output(match row.next() {
                Some(part) => CellValue::String(part),
                None => pad.clone(),
            })?)?;
        }
    }
    array.finish().map(FormulaValue::Array)
}

// -- Several values as one text --

/// The text that TEXTJOIN builds.
struct Joined<'v> {
    text: String,
    units: usize,
    /// The values that were added.
    count: u64,
    delimiters: &'v RangeView,
    /// The delimiters with characters and their offsets, as many as fit into one text.
    filled: Vec<(u64, &'v CellValue)>,
    /// The length of all delimiters together.
    delimiter_units: usize,
}

impl Joined<'_> {
    /// Adds `text`, after a delimiter if it is not the first value.
    fn push(&mut self, text: &str, ctx: &Evaluator) -> Result<()> {
        if self.count > 0 && self.delimiter_units > 0 {
            let offset = (self.count - 1) % self.delimiters.len();
            let delimiter = coerce_to_string(self.delimiters.get(offset));
            self.append(&delimiter, ctx)?;
        }
        self.count += 1;
        self.append(text, ctx)
    }

    fn append(&mut self, text: &str, ctx: &Evaluator) -> Result<()> {
        self.units = self.units.saturating_add(units(text));
        if self.units > MAX_TEXT_UNITS {
            return Err(value_error());
        }
        check_text_bytes(ctx, self.text.len().saturating_add(text.len()))?;
        self.text.push_str(text);
        Ok(())
    }

    /// Adds `count` blank cells.
    fn push_blanks(&mut self, count: u64, ctx: &Evaluator) -> Result<()> {
        // The numbers of the delimiters in front of these texts; the first text of
        // all has none.
        let start = self.count.saturating_sub(1);
        self.count = self.count.saturating_add(count);
        let end = self.count.saturating_sub(1);
        if self.delimiter_units == 0 || start >= end {
            return Ok(());
        }
        let length = self.delimiters.len();
        let rounds = (end - start) / length;
        if rounds.saturating_mul(self.delimiter_units as u64) > MAX_TEXT_UNITS as u64 {
            return Err(value_error());
        }
        // The first round begins at the delimiter in front of the first blank cell.
        let mut index = self
            .filled
            .partition_point(|&(offset, _)| offset < start % length);
        for round in start / length..=(end - 1) / length {
            while let Some(&(offset, delimiter)) = self.filled.get(index) {
                if round * length + offset >= end {
                    return Ok(());
                }
                ctx.charge_evaluation_work(1)?;
                self.append(&coerce_to_string(delimiter), ctx)?;
                index += 1;
            }
            index = 0;
        }
        Ok(())
    }
}

/// The values of an argument of TEXTJOIN. The error value of an argument that is
/// no range and no array is a failure.
fn joined_values(arg: &Expr, ctx: &mut Evaluator) -> Result<RangeView> {
    let resolved = ctx.resolve_index(arg)?;
    match resolved.as_deref().unwrap_or(arg) {
        range @ (Expr::Range { .. } | Expr::Array(_)) => range_arg(range, ctx),
        arg => Ok(RangeView::single(checked(ctx.eval_expr(arg)?)?)),
    }
}

/// TEXTJOIN(delimiter, ignore_empty, text1, \[text2\], ...) - the values with
/// delimiters between them, which are used one after the other and then from
/// the first again.
///
/// The value of `ignore_empty` is TRUE when it is empty between commas. The first
/// error value among the arguments comes before one in a range or an array. More
/// than 32,767 characters are #VALUE!.
fn fn_textjoin(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("TEXTJOIN", args, 3, 255)?;
    let delimiters = joined_values(&args[0], ctx)?;
    let ignores_empty = match given(args, 1) {
        Some(arg) => coerce_to_bool(&ctx.eval_expr(arg)?)?,
        None => true,
    };
    let mut views = Vec::with_capacity(args.len() - 2);
    for arg in &args[2..] {
        views.push(joined_values(arg, ctx)?);
    }
    for view in views.iter().chain([&delimiters]) {
        ctx.charge_evaluation_work(view.non_empty_count())?;
    }
    if let Some(code) = delimiters.distinct_values().find_map(error_code) {
        return Err(failure(code));
    }
    let mut delimiter_units = 0_usize;
    let mut filled = Vec::new();
    for (offset, value) in delimiters.non_empty() {
        let length = units(&coerce_to_string(value));
        if length > 0 {
            filled.push((offset, value));
            delimiter_units = delimiter_units.saturating_add(length);
        }
        // Every use of all delimiters is too long then.
        if delimiter_units > MAX_TEXT_UNITS {
            break;
        }
    }
    let first_error = views
        .iter()
        .flat_map(RangeView::distinct_values)
        .find_map(error_value);
    if let Some(error) = first_error {
        return Ok(error);
    }
    let mut joined = Joined {
        text: String::new(),
        units: 0,
        count: 0,
        delimiters: &delimiters,
        filled,
        delimiter_units,
    };
    for view in &views {
        let mut next = 0;
        for (offset, value) in view.non_empty() {
            if ignores_empty && is_empty_text(value) {
                continue;
            }
            if !ignores_empty {
                joined.push_blanks(offset - next, ctx)?;
                next = offset + 1;
            }
            joined.push(&coerce_to_string(value), ctx)?;
        }
        if !ignores_empty {
            joined.push_blanks(view.len() - next, ctx)?;
        }
    }
    finished_text(ctx, joined.text)
}

/// The value as VALUETOTEXT and ARRAYTOTEXT write it: `strict` text is in
/// quotation marks, with those in it doubled.
fn written(value: &CellValue, strict: bool) -> String {
    let text = coerce_to_string(value);
    if strict && matches!(value, CellValue::String(_) | CellValue::RichString(_)) {
        return format!("\"{}\"", text.replace('"', "\"\""));
    }
    text
}

/// Whether the argument at `index` asks for the strict format: 1, not 0, after
/// rounding down. Other numbers are #VALUE!.
fn is_strict(args: &[Expr], index: usize, ctx: &mut Evaluator) -> Result<bool> {
    zero_or_one(snapped_floor(number_or(args, index, 0.0, ctx)?))
}

/// VALUETOTEXT(value, \[format\]) - the text of the value, also of an error
/// value. With the format 1 text is in quotation marks.
fn fn_valuetotext(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("VALUETOTEXT", args, 1, 2)?;
    let value = ctx.eval_expr(&args[0])?;
    let strict = is_strict(args, 1, ctx)?;
    let bytes = coerce_to_string(&value).len();
    check_text_bytes(ctx, bytes)?;
    cell_text(ctx, written(&value, strict))
}

/// ARRAYTOTEXT(array, \[format\]) - the texts of all values, separated by a
/// comma and a space. With the format 1 it is an array constant, with text in
/// quotation marks, commas between columns, and semicolons between rows.
///
/// Error values in a range or an array are written as text, but one cell or
/// value that is an error is the result, and a single blank cell is #VALUE!.
fn fn_arraytotext(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("ARRAYTOTEXT", args, 1, 2)?;
    let resolved = ctx.resolve_index(&args[0])?;
    let arg = resolved.as_deref().unwrap_or(&args[0]);
    let view = range_arg(arg, ctx)?;
    if view.len() == 1 && !matches!(arg, Expr::Array(_)) {
        checked(view.get(0).clone())?;
        if matches!(view.get(0), CellValue::Empty) {
            return Err(value_error());
        }
    }
    let strict = is_strict(args, 1, ctx)?;
    let separator_units = if strict { 1 } else { 2 };
    let separators = (view.len() - 1).saturating_mul(separator_units);
    if separators > MAX_TEXT_UNITS as u64 {
        return Err(value_error());
    }
    let width = view.area().width();
    let mut text = String::new();
    let mut length = 0_usize;
    let mut push = |part: &str| {
        length = length.saturating_add(units(part));
        if length > MAX_TEXT_UNITS {
            let bytes = text.len().saturating_add(part.len());
            ctx.budget.charge_output_bytes(bytes as u64)?;
            return Err(value_error());
        }
        check_text_bytes(ctx, text.len().saturating_add(part.len()))?;
        text.push_str(part);
        Ok(())
    };
    if strict {
        push("{")?;
    }
    for offset in 0..view.len() {
        if offset > 0 {
            push(match (strict, offset % width) {
                (false, _) => ", ",
                (true, 0) => ";",
                (true, _) => ",",
            })?;
        }
        push(&written(view.get(offset), strict))?;
    }
    if strict {
        push("}")?;
    }
    finished_text(ctx, text)
}
