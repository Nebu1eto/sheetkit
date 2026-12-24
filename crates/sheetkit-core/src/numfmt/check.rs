//! Check of the format codes that a caller supplies: Excel reports a workbook
//! with a code that it cannot read as damaged.
//!
//! The rules cover the codes that Excel 16.118 refused. A shape that was not
//! measured passes.

use super::tokens::{
    parse_sections, spelled_digit, split_first_char, strip_prefix_ignore_case, BracketGroup,
    DatePart, DigitKind, Section, SectionKind, Token, MAX_SECTIONS,
};
use crate::error::{Error, Result};

/// Most decimals of a second.
const MAX_SECOND_DECIMALS: u8 = 3;

/// UTF-16 units of a code that Excel reads. It drops the rest without a message, also
/// within a quoted text or a bracket, and saves the workbook without it.
const READ_UNITS: usize = 255;

/// Most `@` placeholders in a code.
const MAX_TEXT_PLACEHOLDERS: usize = 32;

/// Most characters of a refused code that the error message repeats.
const SHOWN_CODE_LEN: usize = 80;

/// Fails with [`Error::InvalidArgument`] if Excel would report a workbook that
/// contains `code` as damaged. For codes from a caller only: a workbook that
/// already has such a code still opens, renders, and saves.
pub(crate) fn check_format_code(code: &str) -> Result<()> {
    let Err(problem) = check(code) else {
        return Ok(());
    };
    let shown: String = code.chars().take(SHOWN_CODE_LEN).collect();
    let more = if shown.len() < code.len() { "..." } else { "" };
    Err(Error::InvalidArgument(format!(
        "number format code '{shown}{more}' {problem}; Excel reports a workbook with such a code \
         as damaged"
    )))
}

/// What Excel refuses about a code, worded to follow the code.
type Problem = &'static str;

fn check(code: &str) -> std::result::Result<(), Problem> {
    let code = read_part(code);
    let notes = check_syntax(code)?;
    let format = parse_sections(code);
    let last = format.sections().count() - 1;
    for (index, (section, notes)) in format.sections().zip(notes).enumerate() {
        check_section(&section, notes, index, last)?;
    }
    Ok(())
}

/// The part of `code` that Excel reads; see [`READ_UNITS`]. Of a last character that is
/// cut in two, Excel keeps the first half as a character, so it stays whole here.
fn read_part(code: &str) -> &str {
    let mut units = 0;
    let end = code.char_indices().find_map(|(index, c)| {
        let is_read = units < READ_UNITS;
        units += c.len_utf16();
        (!is_read).then_some(index)
    });
    end.map_or(code, |end| &code[..end])
}

/// What the tokens of a section do not tell.
#[derive(Debug, Clone, Copy, Default)]
struct SectionNotes {
    /// Has a bare `b`, `e`, or `g`: parts of a date that are shown as they are.
    calendar_letter: bool,
    /// Number of `E+` and `E-` markers.
    exponents: usize,
    colors: usize,
}

/// Checks what is lost once a code is parsed, and returns the notes about its
/// sections.
fn check_syntax(code: &str) -> std::result::Result<[SectionNotes; MAX_SECTIONS], Problem> {
    let mut notes = [SectionNotes::default(); MAX_SECTIONS];
    let mut section = 0;
    let mut text_size = 0;
    let mut text_placeholders = 0;
    let mut rest = code;
    while let Some((ch, symbol, after)) = split_first_char(rest) {
        rest = after;
        match ch.to_ascii_lowercase() {
            ';' => {
                section += 1;
                if section == MAX_SECTIONS {
                    return Err("has more than four sections");
                }
            }
            '"' => {
                let (quoted, after) = after
                    .split_once('"')
                    .ok_or("has a quotation mark without a closing one")?;
                rest = after;
                text_size += quoted_size(quoted);
            }
            '\\' | '_' | '*' => {
                let (_, target, after) = split_first_char(after)
                    .ok_or("ends with a character that needs another one after it")?;
                rest = after;
                if ch == '\\' {
                    text_size += single_size(target);
                }
            }
            '[' => {
                let (group, after) = after
                    .split_once(']')
                    .ok_or("has a bracket without a closing one")?;
                rest = after;
                match BracketGroup::parse(group) {
                    BracketGroup::Color => notes[section].colors += 1,
                    BracketGroup::Other if is_unknown_name(group) => {
                        return Err("has an unknown name in brackets");
                    }
                    _ => {}
                }
                if notes[section].colors > 1 {
                    return Err("has two colors in one section");
                }
            }
            '@' => text_placeholders += 1,
            'n' => return Err("has the letter n outside quotation marks"),
            'e' => match after.strip_prefix(['+', '-']) {
                Some(after) => {
                    rest = after;
                    notes[section].exponents += 1;
                }
                None => notes[section].calendar_letter = true,
            },
            'g' => match strip_prefix_ignore_case(after, "eneral") {
                Some(after) => rest = after,
                None => notes[section].calendar_letter = true,
            },
            'b' => notes[section].calendar_letter = true,
            // Date letters, and those of `AM/PM`.
            'y' | 'm' | 'd' | 'h' | 's' | 'a' | 'p' => {}
            'a'..='z' => text_size += single_size(symbol),
            _ => {}
        }
    }
    if text_size > MAX_TEXT_SIZE {
        return Err("has too much text");
    }
    if text_placeholders > MAX_TEXT_PLACEHOLDERS {
        return Err("has more than 32 @ placeholders");
    }
    Ok(notes)
}

/// Most bytes that the literal text of a code may take up in Excel.
///
/// Excel limits its own encoding of a code, not the length of the code: 1,000
/// digits pass, but not 123 quoted or 83 escaped letters. A run of quoted text
/// takes two bytes and two more for each UTF-16 unit, and a single character
/// one byte more than its units. This is the most lenient reading of the
/// measured limits; what the other parts of a code take up is not counted.
const MAX_TEXT_SIZE: usize = 247;

/// Bytes of a run of quoted text in Excel's encoding.
fn quoted_size(text: &str) -> usize {
    match text.encode_utf16().count() {
        0 => 0,
        units => 2 + 2 * units,
    }
}

/// Bytes of a character outside quotation marks in Excel's encoding.
fn single_size(symbol: &str) -> usize {
    1 + 2 * symbol.encode_utf16().count()
}

/// Whether the content of a bracket group is empty or a word without a
/// meaning, such as `Foo` or `Color99`.
fn is_unknown_name(group: &str) -> bool {
    let is_digit_shape = strip_prefix_ignore_case(group, "dbnum")
        .is_some_and(|number| matches!(number, "1" | "2" | "3" | "4"));
    !is_digit_shape
        && group
            .chars()
            .next()
            .is_none_or(|first| first.is_ascii_alphabetic())
}

/// Checks the section at `index` of a code whose last section is at `last`.
fn check_section(
    section: &Section<'_, '_>,
    notes: SectionNotes,
    index: usize,
    last: usize,
) -> std::result::Result<(), Problem> {
    let tokens = section.tokens;
    let count =
        |is_counted: fn(&Token<'_>) -> bool| tokens.iter().filter(|t| is_counted(t)).count();
    let texts = count(|token| matches!(token, Token::TextPlaceholder));
    let generals = count(|token| matches!(token, Token::General));
    let is_date = section.kind == SectionKind::Date;
    let has_digits = has_digits(section);

    if index >= 2 && section.condition.is_some() {
        return Err("has a condition after its second section");
    }
    if index + 1 == MAX_SECTIONS && (has_digits || is_date) {
        return Err("has a digit or date placeholder in its fourth section, which is for text");
    }
    if has_digits && (is_date || notes.calendar_letter) {
        return Err("has both digit and date placeholders in one section");
    }
    if texts > 0 {
        if has_digits || is_date || generals > 0 {
            return Err("has both @ and another placeholder in one section");
        }
        if index < last {
            return Err("has an @ before its last section");
        }
    }
    if generals > 1 || generals == 1 && has_digits {
        return Err("has both General and another number placeholder in one section");
    }
    if is_date {
        return check_date(tokens);
    }
    if has_digits {
        check_exponent(tokens, notes.exponents)?;
        check_fraction(tokens)?;
    }
    Ok(())
}

/// Whether a section has digit placeholders, other than the decimals that may
/// follow a point in a date.
fn has_digits(section: &Section<'_, '_>) -> bool {
    let is_date = section.kind == SectionKind::Date;
    let mut decimals = 0;
    for token in section.tokens {
        match token {
            Token::DecimalPoint if is_date => decimals = MAX_SECOND_DECIMALS,
            Token::Digit(DigitKind::Zero) if decimals > 0 => decimals -= 1,
            Token::Digit(_) => return true,
            _ => decimals = 0,
        }
    }
    false
}

fn check_date(tokens: &[Token<'_>]) -> std::result::Result<(), Problem> {
    let mut elapsed = 0;
    for token in tokens {
        match token {
            Token::Date(DatePart::FractionalSecond(width)) if *width > MAX_SECOND_DECIMALS => {
                return Err("has more than three decimals of a second");
            }
            Token::Date(DatePart::Elapsed(..)) => elapsed += 1,
            _ => {}
        }
    }
    if elapsed > 1 {
        return Err("has two elapsed times in one section");
    }
    Ok(())
}

/// Checks the exponent of a section with digit placeholders and `exponents`
/// exponent markers.
fn check_exponent(tokens: &[Token<'_>], exponents: usize) -> std::result::Result<(), Problem> {
    let marker = tokens
        .iter()
        .position(|token| matches!(token, Token::Exponent { .. }));
    let Some(marker) = marker else {
        return Ok(());
    };
    let is_digit = |token: &Token<'_>| matches!(token, Token::Digit(_));
    let is_complete =
        tokens[..marker].iter().any(is_digit) && tokens[marker..].iter().any(is_digit);
    if exponents > 1 || !is_complete {
        return Err("has an exponent without digits on both sides");
    }
    Ok(())
}

/// Checks the `/` of a section with digit placeholders.
fn check_fraction(tokens: &[Token<'_>]) -> std::result::Result<(), Problem> {
    let mut bars = tokens
        .iter()
        .enumerate()
        .filter(|(_, token)| matches!(token, Token::FractionBar));
    let Some((bar, _)) = bars.next() else {
        return Ok(());
    };
    let is_space = |token: &&Token<'_>| matches!(token, Token::Literal(" "));
    let is_number = |token: Option<&Token<'_>>| {
        token
            .is_some_and(|token| matches!(token, Token::Digit(_)) || spelled_digit(token).is_some())
    };
    let before = tokens[..bar].iter().rev().find(|token| !is_space(token));
    let after = tokens[bar + 1..].iter().find(|token| !is_space(token));
    if bars.next().is_some() || !is_number(before) || !is_number(after) {
        return Err("has a / that is not between two numbers");
    }
    if tokens.contains(&Token::DecimalPoint) {
        return Err("has both a fraction and a decimal point in one section");
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Codes that Excel 16.118 opened.
    const OPENED: &[&str] = &[
        "0;0;0;\"x\"",
        "0 \"a\" 0",
        "#,##0.00.00",
        "@@",
        "abc",
        "x0",
        "[$-FFFFFF]0",
        "[DBNum1]0",
        "0 10/16",
        "0 1/?",
        "0;0;0;General",
        "General\" units\"",
        "[Red]General",
        "[>5]0;[<2]0;0",
        "[=1]0;[=2]0;0;@",
        "yyyy.0",
        "h:mm.00",
        "[ss].000",
        "yyyy\"0\"",
        "[Color 5]0",
        "[$USD]0",
        "[$]0",
        "[>x]0",
        "0%%",
        "General;General;General;@",
        "0E+00",
        "##0.0E+0",
        "m/d/yy h:mm",
        "_($* #,##0.00_);_($* (#,##0.00);_($* \"-\"??_);_(@_)",
        "[$-409]h:mm AM/PM",
        "0.0,,\"M\"",
        "mm:ss.0",
        "[ss]",
        "0.",
        ".",
        "#",
        "?",
        "@ ",
        "\"\"",
        "-",
        "$0",
        "0 \"@\"",
        "yyyy-mm-ddThh:mm:ssZ",
        "d mmm yyyy",
        "0.00 \u{20ac}",
        "0 x",
        "[$-411]ge.m.d",
        "[$-411]ggge\"y\"m\"m\"",
        "General yyyy",
        "1/?",
        "0;",
        "0;;;",
        "0;0;",
        "[Red]",
        "[h]:mm:ss",
        "mm:ss.000",
        "ss.00",
        "s.000",
        "[$-F800]dddd, mmmm dd, yyyy",
        "[$-x-sysdate]dddd",
        "[$\u{20ac}-407]#,##0.00",
        "#,##0.00 [$\u{20ac}-407]",
        "aaa",
        "yyyy\"\u{5e74}\"m\"\u{6708}\"d\"\u{65e5}\"",
        "0.00%;[Red]-0.00%",
        "[>=1000]0,\"K\";0",
        "0\"@\"",
        "\\@0",
        "0\\@",
        "@\" 0\"",
        "[<=9999999]###-####;(###) ###-####",
        "AM/PM",
        "A/P",
        "0 k",
    ];

    /// Codes with which Excel 16.118 reported the workbook as damaged.
    const REFUSED: &[&str] = &[
        "0;0;0;0@",
        "0;0;0;#",
        "0;0;0;?@",
        "0;0;0;0",
        "0;0;0;yyyy@",
        "0;0;0;@0",
        "0;0;0;0;0",
        "0@",
        "0.00@",
        "@0",
        "\"abc",
        "[Red",
        "yyyy0",
        "0yyyy",
        "h:mm 0",
        "[Foo]0",
        "[Color99]0",
        "[>5]0;[<2]0;[=3]0",
        "0/0/0",
        "0E",
        "E+0",
        "General0",
        "General General",
        "0\\",
        "0_",
        "0*",
        "[h]:[m]",
        "n0",
        "0;0;0;\"x\"0",
        "@;0",
        "@;@",
        "0;\"neg\"@;0;@",
        "[<0]\"(\"@\")\";0",
        "0;0;0;@;@",
        "0;0;0;\"x\";\"y\"",
        "yyyy@",
        "General@",
        "0;@;0",
        "[>5]0;[<2]0;[=3]\"x\"",
        "0E+",
        "0E0",
        "0 e",
        "/0",
        "0/",
        "0/x",
        "ss.0000",
        "[h]0",
        "[]0",
        "[Color0]0",
        "[Red][Blue]0",
        "[h] [m]",
        "0 kg",
        "0 h",
        "m\"m\" 0",
        "[ENG][$-409]d\\-mmm\\-yy;@",
        "[NatNum1]0",
        "[DBNum5]0",
        "n",
        "0 \"km\"/\"h\"",
        "0.0 1/2",
        "0;0;[=3]0",
        "yyyy.0000",
        "[Red][>5][Blue]0",
        "0;0;0;@;",
        "0;@;",
        "0E+0E+0",
        "[hh]:[mm]",
        "s.0000",
        "h AM/PM 0",
        "0 g",
        "0 b",
        "0 m",
    ];

    #[test]
    fn codes_are_refused_as_in_excel() {
        let wrong = |codes: &[&'static str], opens: bool| -> Vec<&'static str> {
            let is_wrong = |code: &&str| check(code).is_ok() != opens;
            codes.iter().copied().filter(is_wrong).collect()
        };
        assert_eq!(wrong(OPENED, true), [""; 0], "wrongly refused");
        assert_eq!(wrong(REFUSED, false), [""; 0], "wrongly accepted");
    }

    #[test]
    fn text_and_placeholder_limits_are_those_of_excel() {
        let quoted = |text: &str, count: usize| format!("0\"{}\"", text.repeat(count));
        for (code, opens) in [
            (quoted("x", 122), true),
            (quoted("x", 123), false),
            (format!("0{}", "\\x".repeat(82)), true),
            (format!("0{}", "\\x".repeat(83)), false),
            (format!("0{}", "x".repeat(82)), true),
            (format!("0{}", "x".repeat(83)), false),
            (quoted("\u{ac00}", 120), true),
            (quoted("\u{ac00}", 200), false),
            (quoted("\u{1f600}", 60), true),
            (quoted("\u{1f600}", 70), false),
            (quoted("x", 60) + &quoted("x", 62), false),
            (quoted("x", 100) + ";" + &quoted("x", 100), false),
            (format!("0{}\"{}\"", "\\x".repeat(40), "x".repeat(62)), true),
            ("@".repeat(32), true),
            ("@".repeat(33), false),
            ("0".repeat(1000), true),
        ] {
            assert_eq!(check(&code).is_ok(), opens, "{code}");
        }
    }

    #[test]
    fn a_long_code_is_checked_as_far_as_excel_reads_it() {
        let zeros = |count: usize| "0".repeat(count);
        let emoji = format!("\"{}\"", "\u{1f600}".repeat(29));
        for (code, opens) in [
            (zeros(8_000), true),
            (zeros(240) + ";0;0;0@", false),
            (zeros(248) + ";0;0;0@", false),
            (zeros(500) + ";0;0;0@", true),
            (zeros(4_096) + ";0;0;0@", true),
            ("0;0;0;0@".to_string() + &zeros(1_000), false),
            ("0;0;0;0@".to_string() + &zeros(4_096), false),
            // The end is dropped in the middle of a text and of an escape.
            (zeros(200) + &format!("\"{}\"", "x".repeat(60)), false),
            (zeros(254) + "\\x", false),
            // Excel keeps the first half of an emoji at the end as a character.
            (zeros(253) + "\\\u{1f600}", true),
            (zeros(253) + "_\u{1f600}", true),
            (zeros(254) + "\u{1f600}", true),
            (zeros(252) + "\"\u{1f600}\"", false),
            (zeros(250) + "[Red]" + &zeros(20), true),
            (zeros(250) + "[Foo]", false),
            // 226 characters of 255 units.
            (zeros(195) + &emoji + ";0;0;0@", true),
        ] {
            assert_eq!(check(&code).is_ok(), opens, "{code}");
        }
    }

    #[test]
    fn built_in_codes_pass() {
        for code in (0..164).filter_map(crate::numfmt::builtin_format_code) {
            assert_eq!(check(code), Ok(()), "{code}");
        }
        // No code at all stands for General.
        assert_eq!(check(""), Ok(()));
    }

    #[test]
    fn the_error_names_the_code_and_the_problem() {
        let message = |code: &str| check_format_code(code).unwrap_err().to_string();
        assert_eq!(
            message("0;0;0;0@"),
            "invalid argument: number format code '0;0;0;0@' has a digit or date placeholder in \
             its fourth section, which is for text; Excel reports a workbook with such a code as \
             damaged"
        );
        let long = message(&"\u{ac00}@".repeat(5_000));
        assert!(
            long.contains("...' has more than 32 @ placeholders"),
            "{long}"
        );
        assert!(long.len() < 500);
    }
}
