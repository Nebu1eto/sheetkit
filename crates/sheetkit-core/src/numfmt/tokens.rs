//! Number-format tokenizer: turns a format code into typed sections once, so
//! that every later question (is it a date, which section applies, where do the
//! digits go) reads tokens instead of rescanning the text.

use std::borrow::Cow;
use std::ops::Range;

use crate::error::{Error, Result};

/// Longest format code, in UTF-8 bytes, that is interpreted.
///
/// Excel caps a custom format code at 255 characters (at most 1,020 UTF-8
/// bytes); the bound leaves margin for other producers and bounds the length
/// of the rendered text.
pub(crate) const MAX_FORMAT_CODE_LEN: usize = 4096;

/// Most sections a format code can hold: positive, negative, zero, and text.
const MAX_SECTIONS: usize = 4;

/// Largest denominator that a fraction format may spell out, such as `?/16`.
/// Excel accepts at most five digits.
const MAX_FIXED_DENOMINATOR: u64 = 99_999;

/// Digit placeholder.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum DigitKind {
    /// `0`: an insignificant digit shows as `0`.
    Zero,
    /// `#`: an insignificant digit shows nothing.
    Hash,
    /// `?`: an insignificant digit shows as a space.
    Space,
}

/// Spelling of the 12-hour clock marker.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum AmPmStyle {
    /// `AM/PM`.
    Full,
    /// `A/P`.
    Upper,
    /// `a/p`.
    Lower,
}

/// Unit of an elapsed-time group such as `[h]`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum ElapsedUnit {
    Hours,
    Minutes,
    Seconds,
}

/// Date or time component; the number is the length of the letter run, or the
/// digit count of a fractional second.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum DatePart {
    Year(u8),
    Month(u8),
    Day(u8),
    Hour(u8),
    Minute(u8),
    Second(u8),
    FractionalSecond(u8),
    AmPm(AmPmStyle),
    Elapsed(ElapsedUnit, u8),
}

/// One element of a format section.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum Token<'a> {
    /// Text shown as is: quoted text, `\x`, a character without a meaning of
    /// its own, or the currency text of `[$text-lcid]`.
    Literal(Cow<'a, str>),
    Digit(DigitKind),
    DecimalPoint,
    /// `,` between digits: group the integer digits by thousands.
    GroupSeparator,
    /// `,` right after the last digit: divide by 1,000.
    Scale,
    Percent,
    /// `E+` (`always_sign`) or `E-`.
    Exponent {
        always_sign: bool,
    },
    FractionBar,
    Date(DatePart),
    General,
    /// `@`.
    TextPlaceholder,
    /// `*x`: repeat `x` to fill the column. Shown as nothing.
    Fill(char),
    /// `_x`: leave the width of `x` blank. Shown as one space.
    Pad(char),
}

impl Token<'_> {
    /// Text of the token in a section where it is not a placeholder, such as
    /// the `/` of a date or the `%` of a number.
    pub(crate) fn literal_text(&self) -> &str {
        match self {
            Token::Literal(text) => text,
            Token::Digit(DigitKind::Zero) => "0",
            Token::Digit(DigitKind::Hash) => "#",
            Token::Digit(DigitKind::Space) => "?",
            Token::DecimalPoint => ".",
            Token::GroupSeparator | Token::Scale => ",",
            Token::Percent => "%",
            Token::Exponent { always_sign: true } => "E+",
            Token::Exponent { always_sign: false } => "E-",
            Token::FractionBar => "/",
            Token::General => "General",
            Token::TextPlaceholder => "@",
            Token::Pad(_) => " ",
            Token::Fill(_) | Token::Date(_) => "",
        }
    }
}

/// Comparison operator of a section condition such as `[>=100]`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Comparison {
    Greater,
    GreaterOrEqual,
    Less,
    LessOrEqual,
    Equal,
    NotEqual,
}

impl Comparison {
    /// Whether `value` compared with `threshold` satisfies the operator.
    fn matches(self, value: f64, threshold: f64) -> bool {
        match self {
            Comparison::Greater => value > threshold,
            Comparison::GreaterOrEqual => value >= threshold,
            Comparison::Less => value < threshold,
            Comparison::LessOrEqual => value <= threshold,
            Comparison::Equal => (value - threshold).abs() < 1e-12,
            Comparison::NotEqual => (value - threshold).abs() >= 1e-12,
        }
    }
}

/// How a section renders a number.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum SectionKind {
    General,
    Number,
    Fraction,
    Scientific,
    Date,
    Text,
}

/// One `;`-separated section of a format code.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Section<'a> {
    /// Colour name without brackets, such as `Red` or `Color 3`.
    pub(crate) color: Option<&'a str>,
    pub(crate) condition: Option<(Comparison, f64)>,
    pub(crate) kind: SectionKind,
    pub(crate) tokens: Vec<Token<'a>>,
}

impl<'a> Section<'a> {
    /// Builds a section from scanned tokens: settles minutes against months,
    /// grouping commas against scaling ones, and the kind.
    fn new(
        color: Option<&'a str>,
        condition: Option<(Comparison, f64)>,
        mut tokens: Vec<Token<'a>>,
    ) -> Self {
        let has = |token: &Token<'_>| tokens.contains(token);
        let kind = if tokens.iter().any(|token| matches!(token, Token::Date(_))) {
            resolve_minutes(&mut tokens);
            SectionKind::Date
        } else if has(&Token::TextPlaceholder) {
            SectionKind::Text
        } else if has(&Token::General) {
            SectionKind::General
        } else if let Some(exponent) = tokens
            .iter()
            .position(|token| matches!(token, Token::Exponent { .. }))
        {
            resolve_commas(&mut tokens[..exponent], false);
            resolve_commas(&mut tokens[exponent..], false);
            resolve_points(&mut tokens, exponent);
            SectionKind::Scientific
        } else if let Some(layout) = FractionLayout::find(&tokens) {
            resolve_commas(&mut tokens[..layout.numerator.start], false);
            resolve_commas(&mut tokens[layout.numerator.start..], false);
            SectionKind::Fraction
        } else {
            resolve_commas(&mut tokens, true);
            let end = tokens.len();
            resolve_points(&mut tokens, end);
            SectionKind::Number
        };
        Section {
            color,
            condition,
            kind,
            tokens,
        }
    }

    /// Whether a conditional section supplies its own negative sign, or shows
    /// no number that would need one.
    fn presents_negative(&self) -> bool {
        for token in &self.tokens {
            match token {
                Token::Literal(text) if text.ends_with(['-', '(']) => return true,
                Token::Digit(_) | Token::General | Token::TextPlaceholder | Token::Date(_) => {
                    return false;
                }
                _ => {}
            }
        }
        true
    }
}

/// A tokenized format code with one to four sections.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct ParsedFormat<'a> {
    pub(crate) sections: Vec<Section<'a>>,
}

impl<'a> ParsedFormat<'a> {
    /// Whether the code formats numbers as dates or times: one of the first
    /// two sections has a date token.
    pub(crate) fn is_date(&self) -> bool {
        self.sections
            .iter()
            .take(2)
            .any(|section| section.kind == SectionKind::Date)
    }

    /// Section that applies to `value`, and whether it formats the absolute
    /// value because the section itself stands for the sign.
    ///
    /// Conditions such as `[>100]` win over the sign-based choice. When none
    /// matches, the first section without a condition applies, or else the
    /// last section.
    pub(crate) fn section_for(&self, value: f64) -> (&Section<'a>, bool) {
        let sections = &self.sections;
        let last = sections.len() - 1;
        let negative = value < 0.0;
        if sections.iter().any(|section| section.condition.is_some()) {
            let index = sections
                .iter()
                .position(|section| {
                    section
                        .condition
                        .is_some_and(|(comparison, threshold)| comparison.matches(value, threshold))
                })
                .or_else(|| {
                    sections
                        .iter()
                        .position(|section| section.condition.is_none())
                })
                .unwrap_or(last);
            let section = &sections[index];
            return (section, negative && section.presents_negative());
        }
        // A closing `@` section, as in `0.00;@`, applies to text only.
        let numeric = if last > 0 && sections[last].kind == SectionKind::Text {
            last
        } else {
            sections.len()
        };
        let index = match numeric {
            1 => return (&sections[0], false),
            _ if negative => 1,
            2 => 0,
            _ if value > 0.0 => 0,
            _ => 2,
        };
        (&sections[index], negative)
    }
}

/// Denominator of a fraction format.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Denominator {
    /// Spelled out, as in `?/16`.
    Fixed(u64),
    /// The closest fraction with a denominator up to this one.
    UpTo(u64),
}

/// Token positions of the parts of a fraction format such as `# ??/??`.
/// Digit tokens before `numerator` belong to the whole number.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct FractionLayout {
    pub(crate) numerator: Range<usize>,
    pub(crate) bar: usize,
    pub(crate) denominator_tokens: Range<usize>,
    pub(crate) denominator: Denominator,
}

impl FractionLayout {
    /// Locates the first `/` with a digit run before it and a denominator after
    /// it, either of which may be separated from it by unquoted spaces.
    pub(crate) fn find(tokens: &[Token<'_>]) -> Option<Self> {
        let bar = tokens
            .iter()
            .position(|token| *token == Token::FractionBar)?;
        let is_space = |token: &&Token<'_>| matches!(token, Token::Literal(text) if text == " ");
        let is_digit = |token: &&Token<'_>| matches!(token, Token::Digit(_));

        let before = &tokens[..bar];
        let end = bar - before.iter().rev().take_while(is_space).count();
        let start = end - before[..end].iter().rev().take_while(is_digit).count();
        if start == end {
            return None;
        }

        let after = &tokens[bar + 1..];
        let first = bar + 1 + after.iter().take_while(is_space).count();
        let slots = tokens[first..].iter().take_while(is_digit).count();
        let (length, denominator) = if slots > 0 {
            let digits = u32::try_from(slots.min(4)).unwrap_or(4);
            (slots, Denominator::UpTo(10u64.pow(digits) - 1))
        } else {
            let spelled: String = tokens[first..].iter().map_while(spelled_digit).collect();
            let denominator = match spelled.parse() {
                Ok(fixed @ 1..=MAX_FIXED_DENOMINATOR) => Denominator::Fixed(fixed),
                // Unusable as written: search as `?` does.
                _ => Denominator::UpTo(9),
            };
            (spelled.len(), denominator)
        };
        (length > 0).then_some(FractionLayout {
            numerator: start..end,
            bar,
            denominator_tokens: first..first + length,
            denominator,
        })
    }
}

/// The digit that a token of a spelled-out denominator stands for.
fn spelled_digit(token: &Token<'_>) -> Option<char> {
    match token {
        Token::Digit(DigitKind::Zero) => Some('0'),
        Token::Literal(text) => match text.as_bytes() {
            [digit @ b'1'..=b'9'] => Some(char::from(*digit)),
            _ => None,
        },
        _ => None,
    }
}

/// Tokenizes a format code. Sections after the fourth are ignored, and a
/// malformed code still yields tokens; only a code longer than
/// [`MAX_FORMAT_CODE_LEN`] is an error.
pub(crate) fn parse_format(code: &str) -> Result<ParsedFormat<'_>> {
    if code.len() > MAX_FORMAT_CODE_LEN {
        return Err(Error::InvalidArgument(format!(
            "number format code is {} bytes long; the limit is {MAX_FORMAT_CODE_LEN}",
            code.len()
        )));
    }
    let mut sections = Vec::new();
    let mut rest = Some(code);
    while let Some(text) = rest {
        if sections.len() == MAX_SECTIONS {
            break;
        }
        let (section, remaining) = scan_section(text);
        sections.push(section);
        rest = remaining;
    }
    Ok(ParsedFormat { sections })
}

/// Scans one section and returns it with the text after its `;`, if any.
fn scan_section(code: &str) -> (Section<'_>, Option<&str>) {
    let mut color = None;
    let mut condition = None;
    let mut tokens = Vec::new();
    let mut rest = code;
    let mut remaining = None;
    while let Some((symbol, after)) = split_first_char(rest) {
        rest = after;
        let token = match symbol {
            ";" => {
                remaining = Some(after);
                break;
            }
            "\"" => {
                let (text, after_quote) = after.split_once('"').unwrap_or((after, ""));
                rest = after_quote;
                if text.is_empty() {
                    continue;
                }
                Token::Literal(Cow::Borrowed(text))
            }
            "\\" | "_" | "*" => {
                let Some((target, after_target)) = split_first_char(after) else {
                    tokens.push(Token::Literal(Cow::Borrowed(symbol)));
                    break;
                };
                rest = after_target;
                match (symbol, target.chars().next()) {
                    ("_", Some(ch)) => Token::Pad(ch),
                    ("*", Some(ch)) => Token::Fill(ch),
                    _ => Token::Literal(Cow::Borrowed(target)),
                }
            }
            "[" => {
                let Some((group, after_group)) = after.split_once(']') else {
                    tokens.push(Token::Literal(Cow::Borrowed(symbol)));
                    continue;
                };
                rest = after_group;
                match BracketGroup::parse(group) {
                    BracketGroup::Elapsed(unit, width) => {
                        Token::Date(DatePart::Elapsed(unit, width))
                    }
                    BracketGroup::Currency(text) if !text.is_empty() => {
                        Token::Literal(Cow::Borrowed(text))
                    }
                    BracketGroup::Color => {
                        color = color.or(Some(group));
                        continue;
                    }
                    BracketGroup::Condition(comparison, threshold) => {
                        condition = condition.or(Some((comparison, threshold)));
                        continue;
                    }
                    BracketGroup::Currency(_) | BracketGroup::Other => continue,
                }
            }
            "0" => Token::Digit(DigitKind::Zero),
            "#" => Token::Digit(DigitKind::Hash),
            "?" => Token::Digit(DigitKind::Space),
            "." => {
                let zeros = leading_run(after, '0');
                let follows_seconds = matches!(
                    tokens.last(),
                    Some(Token::Date(
                        DatePart::Second(_) | DatePart::Elapsed(ElapsedUnit::Seconds, _)
                    ))
                );
                if follows_seconds && zeros > 0 {
                    // Zeros beyond the first 255 stay literal zeros.
                    let width = u8::try_from(zeros).unwrap_or(u8::MAX);
                    rest = &after[usize::from(width)..];
                    Token::Date(DatePart::FractionalSecond(width))
                } else {
                    Token::DecimalPoint
                }
            }
            "," => Token::GroupSeparator,
            "%" => Token::Percent,
            "/" => Token::FractionBar,
            "@" => Token::TextPlaceholder,
            _ => {
                let (token, after_token) = scan_letter(symbol, after);
                rest = after_token;
                token
            }
        };
        tokens.push(token);
    }
    (Section::new(color, condition, tokens), remaining)
}

/// Token that starts with `symbol`, a character without special syntax, and
/// the text after it.
fn scan_letter<'a>(symbol: &'a str, after: &'a str) -> (Token<'a>, &'a str) {
    let literal = (Token::Literal(Cow::Borrowed(symbol)), after);
    let letter = symbol.as_bytes()[0].to_ascii_lowercase();
    let part: fn(u8) -> DatePart = match letter {
        b'y' => DatePart::Year,
        b'm' => DatePart::Month,
        b'd' => DatePart::Day,
        b'h' => DatePart::Hour,
        b's' => DatePart::Second,
        b'a' => {
            if let Some(after) = strip_prefix_ignore_case(after, "m/pm") {
                return (Token::Date(DatePart::AmPm(AmPmStyle::Full)), after);
            }
            let Some(after) = strip_prefix_ignore_case(after, "/p") else {
                return literal;
            };
            let style = if symbol == "a" {
                AmPmStyle::Lower
            } else {
                AmPmStyle::Upper
            };
            return (Token::Date(DatePart::AmPm(style)), after);
        }
        b'e' => {
            return if let Some(after) = after.strip_prefix('+') {
                (Token::Exponent { always_sign: true }, after)
            } else if let Some(after) = after.strip_prefix('-') {
                (Token::Exponent { always_sign: false }, after)
            } else {
                literal
            };
        }
        b'g' => {
            return match strip_prefix_ignore_case(after, "eneral") {
                Some(after) => (Token::General, after),
                None => literal,
            };
        }
        _ => return literal,
    };
    let more = leading_run(after, char::from(letter));
    let width = u8::try_from(more + 1).unwrap_or(u8::MAX);
    (Token::Date(part(width)), &after[more..])
}

/// Meaning of a `[...]` group.
enum BracketGroup<'a> {
    Color,
    Condition(Comparison, f64),
    Elapsed(ElapsedUnit, u8),
    /// `[$text-lcid]`; the text may be empty, as in `[$-409]`.
    Currency(&'a str),
    /// Not interpreted, such as `[DBNum1]`.
    Other,
}

impl<'a> BracketGroup<'a> {
    fn parse(group: &'a str) -> Self {
        if let Some(locale) = group.strip_prefix('$') {
            let text = locale.split_once('-').map_or(locale, |(text, _)| text);
            return BracketGroup::Currency(text);
        }
        if is_color(group) {
            return BracketGroup::Color;
        }
        if let Some((comparison, threshold)) = parse_condition(group) {
            return BracketGroup::Condition(comparison, threshold);
        }
        let Some(first) = group.chars().next() else {
            return BracketGroup::Other;
        };
        let unit = match first.to_ascii_lowercase() {
            'h' => ElapsedUnit::Hours,
            'm' => ElapsedUnit::Minutes,
            's' => ElapsedUnit::Seconds,
            _ => return BracketGroup::Other,
        };
        if leading_run(group, first) == group.len() {
            BracketGroup::Elapsed(unit, u8::try_from(group.len()).unwrap_or(u8::MAX))
        } else {
            BracketGroup::Other
        }
    }
}

/// Whether `group` names a colour: one of the eight names, or `Color 1` to
/// `Color 56` with or without the space.
fn is_color(group: &str) -> bool {
    const NAMES: [&str; 8] = [
        "black", "blue", "cyan", "green", "magenta", "red", "white", "yellow",
    ];
    NAMES.iter().any(|name| group.eq_ignore_ascii_case(name))
        || strip_prefix_ignore_case(group, "color")
            .and_then(|number| number.trim_start().parse().ok())
            .is_some_and(|number: u8| (1..=56).contains(&number))
}

/// Parses the content of a condition group, such as `>100`, `<=0`, or `<>5`.
fn parse_condition(group: &str) -> Option<(Comparison, f64)> {
    const OPERATORS: [(&str, Comparison); 7] = [
        (">=", Comparison::GreaterOrEqual),
        ("<=", Comparison::LessOrEqual),
        ("<>", Comparison::NotEqual),
        ("!=", Comparison::NotEqual),
        (">", Comparison::Greater),
        ("<", Comparison::Less),
        ("=", Comparison::Equal),
    ];
    let group = group.trim();
    let (threshold, comparison) = OPERATORS
        .iter()
        .find_map(|(operator, comparison)| Some((group.strip_prefix(operator)?, *comparison)))?;
    Some((comparison, threshold.trim().parse().ok()?))
}

/// Turns `m` and `mm` into minutes when the previous date token is an hour or
/// the next one is a second. Literals in between do not matter.
fn resolve_minutes(tokens: &mut [Token<'_>]) {
    let mut parts: Vec<&mut DatePart> = tokens
        .iter_mut()
        .filter_map(|token| match token {
            Token::Date(part) => Some(part),
            _ => None,
        })
        .collect();
    for i in 0..parts.len() {
        let DatePart::Month(width @ 1..=2) = *parts[i] else {
            continue;
        };
        let after_hour = i > 0
            && matches!(
                parts[i - 1],
                DatePart::Hour(_) | DatePart::Elapsed(ElapsedUnit::Hours, _)
            );
        let before_second = matches!(
            parts.get(i + 1),
            Some(DatePart::Second(_) | DatePart::Elapsed(ElapsedUnit::Seconds, _))
        );
        if after_hour || before_second {
            *parts[i] = DatePart::Minute(width);
        }
    }
}

/// Settles the commas of a digit area: grouping between digits, scaling right
/// after the last digit when `scales`, and otherwise literal.
fn resolve_commas(tokens: &mut [Token<'_>], scales: bool) {
    let is_digit = |token: &Token<'_>| matches!(token, Token::Digit(_));
    let first = tokens.iter().position(is_digit);
    let last = tokens.iter().rposition(is_digit);
    let mut trailing = scales;
    for (i, token) in tokens.iter_mut().enumerate() {
        let after_digit = first.is_some_and(|first| first < i);
        if after_digit && last.is_some_and(|last| i < last) {
            continue;
        }
        if *token == Token::GroupSeparator {
            *token = if after_digit && trailing {
                Token::Scale
            } else {
                Token::Literal(Cow::Borrowed(","))
            };
        } else if after_digit && last != Some(i) && *token != Token::DecimalPoint {
            trailing = false;
        }
    }
}

/// Keeps the first decimal point before `end` and makes every other one
/// literal, likewise every exponent marker after `end`.
fn resolve_points(tokens: &mut [Token<'_>], end: usize) {
    let mut seen = false;
    for (i, token) in tokens.iter_mut().enumerate() {
        let extra = match token {
            Token::DecimalPoint => std::mem::replace(&mut seen, true) || i > end,
            Token::Exponent { .. } => i > end,
            _ => false,
        };
        if extra {
            *token = Token::Literal(Cow::Owned(token.literal_text().to_string()));
        }
    }
}

/// Splits off the first character as a string slice.
fn split_first_char(text: &str) -> Option<(&str, &str)> {
    let first = text.chars().next()?;
    Some(text.split_at(first.len_utf8()))
}

/// Length of the run of the ASCII character `letter`, in either case, that
/// `text` starts with.
fn leading_run(text: &str, letter: char) -> usize {
    text.chars()
        .take_while(|ch| ch.eq_ignore_ascii_case(&letter))
        .count()
}

/// `text` without the ASCII `prefix`, compared case-insensitively.
fn strip_prefix_ignore_case<'a>(text: &'a str, prefix: &str) -> Option<&'a str> {
    let head = text.get(..prefix.len())?;
    head.eq_ignore_ascii_case(prefix)
        .then(|| &text[prefix.len()..])
}

#[cfg(test)]
mod tests {
    use super::*;

    fn section(code: &str) -> Section<'_> {
        parse_format(code).unwrap().sections.remove(0)
    }

    fn literal(text: &str) -> Token<'_> {
        Token::Literal(Cow::Borrowed(text))
    }

    #[test]
    fn sections_split_only_at_bare_semicolons() {
        let count = |code| parse_format(code).unwrap().sections.len();
        assert_eq!(count("0.00"), 1);
        assert_eq!(count("0.00;-0.00;\"zero\""), 3);
        assert_eq!(count("\"a;b\""), 1);
        assert_eq!(count("0\\;0"), 1);
        assert_eq!(count("0_;0*;0"), 1);
        assert_eq!(count(";;;"), 4);
        assert_eq!(count("0;0;0;0;0;0"), 4);
    }

    #[test]
    fn bracket_groups_never_leak_into_the_tokens() {
        let zero = || Token::Digit(DigitKind::Zero);
        for (code, color) in [
            ("[Red]0", Some("Red")),
            ("[Color 3]0", Some("Color 3")),
            ("[color56]0", Some("color56")),
            ("[Color57]0", None),
            ("[DBNum1]0", None),
            ("[$-409]0", None),
        ] {
            let section = section(code);
            assert_eq!(section.color, color, "{code}");
            assert_eq!(section.tokens, vec![zero()], "{code}");
        }
        assert_eq!(section("[$USD]0").tokens, vec![literal("USD"), zero()]);
        assert_eq!(section("[$$-409]0").tokens, vec![literal("$"), zero()]);
        assert_eq!(section("[0").tokens, vec![literal("["), zero()]);
    }

    #[test]
    fn condition_operators() {
        for (group, comparison, threshold) in [
            (">100", Comparison::Greater, 100.0),
            (">=50", Comparison::GreaterOrEqual, 50.0),
            ("<1000", Comparison::Less, 1000.0),
            ("<=0", Comparison::LessOrEqual, 0.0),
            ("=0", Comparison::Equal, 0.0),
            ("<>5", Comparison::NotEqual, 5.0),
            ("!=5", Comparison::NotEqual, 5.0),
            (" >= -2.5 ", Comparison::GreaterOrEqual, -2.5),
        ] {
            assert_eq!(parse_condition(group), Some((comparison, threshold)));
        }
        assert_eq!(parse_condition("Red"), None);
        assert_eq!(parse_condition(""), None);
        let section = section("[Red][>100]0.00");
        assert_eq!(section.condition, Some((Comparison::Greater, 100.0)));
        assert!(Comparison::Greater.matches(150.0, 100.0));
        assert!(!Comparison::Greater.matches(100.0, 100.0));
    }

    #[test]
    fn commas_group_scale_or_stay_literal() {
        let commas = |code| {
            let tokens = section(code).tokens;
            let count = |wanted: &Token<'_>| tokens.iter().filter(|t| *t == wanted).count();
            (
                count(&Token::GroupSeparator),
                count(&Token::Scale),
                count(&literal(",")),
            )
        };
        assert_eq!(commas("#,##0"), (1, 0, 0));
        assert_eq!(commas("\u{e9}#,##0.00"), (1, 0, 0));
        assert_eq!(commas("0.0,,\"M\""), (0, 2, 0));
        assert_eq!(commas("#,##0,"), (1, 1, 0));
        assert_eq!(commas(",0"), (0, 0, 1));
        assert_eq!(commas("0 ,"), (0, 0, 1));
        assert_eq!(commas("0\",\"0"), (0, 0, 1));
        assert_eq!(commas("0\\,0"), (0, 0, 1));
        assert_eq!(commas(",,,,"), (0, 0, 4));
    }

    #[test]
    fn section_kinds() {
        for (code, kind) in [
            ("", SectionKind::Number),
            ("0.00", SectionKind::Number),
            ("\"yyyy\"0", SectionKind::Number),
            ("0.00\"E\"", SectionKind::Number),
            ("0\"/\"0", SectionKind::Number),
            ("/?", SectionKind::Number),
            ("[Red]General", SectionKind::General),
            ("# ?/?", SectionKind::Fraction),
            ("# ?/16", SectionKind::Fraction),
            ("0.0E+0", SectionKind::Scientific),
            ("yyyy-mm-dd", SectionKind::Date),
            ("[s]", SectionKind::Date),
            ("h 0 ?/?", SectionKind::Date),
            ("\"x: \"@", SectionKind::Text),
        ] {
            assert_eq!(section(code).kind, kind, "{code}");
        }
    }

    #[test]
    fn length_bound_is_inclusive() {
        let longest = "0".repeat(MAX_FORMAT_CODE_LEN);
        assert!(parse_format(&longest).is_ok());
        assert!(parse_format(&format!("{longest}0")).is_err());
    }
}
