//! Number-format tokenizer: turns a format code into typed sections once, so
//! that every later question (is it a date, which section applies, where do the
//! digits go) reads tokens instead of rescanning the text.

use std::ops::Range;

use crate::error::{Error, Result};

/// Longest format code, in UTF-8 bytes, that is interpreted.
///
/// Excel caps a custom format code at 255 characters (at most 1,020 UTF-8
/// bytes); the bound leaves margin for other producers and bounds the length
/// of the rendered text.
pub(crate) const MAX_FORMAT_CODE_LEN: usize = 4096;

/// Most sections a format code can hold: positive, negative, zero, and text.
pub(super) const MAX_SECTIONS: usize = 4;

/// Tokens kept without a heap allocation. The longest built-in code, an
/// accounting format with four sections, has 35.
const INLINE_TOKENS: usize = 40;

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
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) enum Token<'a> {
    /// Text shown as is: quoted text, `\x`, a character without a meaning of
    /// its own, or the currency text of `[$text-lcid]`.
    Literal(&'a str),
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

impl<'a> Token<'a> {
    /// Text of the token in a section where it is not a placeholder, such as
    /// the `/` of a date or the `%` of a number.
    pub(crate) fn literal_text(&self) -> &'a str {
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

/// Tokens of a format code. The heap is used only past [`INLINE_TOKENS`].
#[derive(Debug, Clone)]
struct TokenBuffer<'a> {
    inline: [Token<'a>; INLINE_TOKENS],
    /// Tokens in use in `inline`, while `spilled` is empty.
    len: usize,
    /// All tokens, once they no longer fit in `inline`.
    spilled: Vec<Token<'a>>,
}

impl<'a> TokenBuffer<'a> {
    fn new() -> Self {
        TokenBuffer {
            inline: [Token::DecimalPoint; INLINE_TOKENS],
            len: 0,
            spilled: Vec::new(),
        }
    }

    fn push(&mut self, token: Token<'a>) {
        if self.spilled.is_empty() {
            if let Some(slot) = self.inline.get_mut(self.len) {
                *slot = token;
                self.len += 1;
                return;
            }
            self.spilled.extend_from_slice(&self.inline);
        }
        self.spilled.push(token);
    }

    fn as_slice(&self) -> &[Token<'a>] {
        if self.spilled.is_empty() {
            &self.inline[..self.len]
        } else {
            &self.spilled
        }
    }

    fn as_mut_slice(&mut self) -> &mut [Token<'a>] {
        if self.spilled.is_empty() {
            &mut self.inline[..self.len]
        } else {
            &mut self.spilled
        }
    }
}

/// What a section says about itself besides its tokens.
#[derive(Debug, Clone, Copy)]
struct SectionHeader<'a> {
    color: Option<&'a str>,
    condition: Option<(Comparison, f64)>,
    kind: SectionKind,
    /// End of the tokens of the section, which follow those of the section
    /// before it.
    end: usize,
}

/// One `;`-separated section of a format code.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) struct Section<'f, 'a> {
    /// Colour name without brackets, such as `Red` or `Color 3`.
    pub(crate) color: Option<&'a str>,
    pub(crate) condition: Option<(Comparison, f64)>,
    pub(crate) kind: SectionKind,
    pub(crate) tokens: &'f [Token<'a>],
}

impl Section<'_, '_> {
    /// Whether a conditional section supplies its own negative sign, or shows
    /// no number that would need one.
    fn presents_negative(&self) -> bool {
        for token in self.tokens {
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

/// Settles the scanned tokens of one section, minutes against months and
/// grouping commas against scaling ones, and returns the kind of the section.
fn settle(tokens: &mut [Token<'_>]) -> SectionKind {
    let (mut date, mut month, mut text, mut general) = (false, false, false, false);
    let (mut bar, mut comma) = (false, false);
    let mut points = 0;
    let mut exponent = None;
    for (i, token) in tokens.iter().enumerate() {
        match token {
            Token::Date(part) => {
                date = true;
                month |= matches!(part, DatePart::Month(_));
            }
            Token::TextPlaceholder => text = true,
            Token::General => general = true,
            Token::FractionBar => bar = true,
            Token::GroupSeparator => comma = true,
            Token::DecimalPoint => points += 1,
            Token::Exponent { .. } => exponent = exponent.or(Some(i)),
            _ => {}
        }
    }
    if date {
        if month {
            resolve_minutes(tokens);
        }
        return SectionKind::Date;
    }
    if text {
        return SectionKind::Text;
    }
    if general {
        return SectionKind::General;
    }
    if let Some(exponent) = exponent {
        if comma {
            resolve_commas(&mut tokens[..exponent], false);
            resolve_commas(&mut tokens[exponent..], false);
        }
        resolve_points(tokens, exponent);
        return SectionKind::Scientific;
    }
    if bar {
        if let Some(layout) = FractionLayout::find(tokens) {
            if comma {
                resolve_commas(&mut tokens[..layout.numerator.start], false);
                resolve_commas(&mut tokens[layout.numerator.start..], false);
            }
            return SectionKind::Fraction;
        }
    }
    if comma {
        resolve_commas(tokens, true);
    }
    if points > 1 {
        resolve_points(tokens, tokens.len());
    }
    SectionKind::Number
}

/// A tokenized format code with one to four sections.
#[derive(Debug, Clone)]
pub(crate) struct ParsedFormat<'a> {
    /// Tokens of all sections, one after the other.
    tokens: TokenBuffer<'a>,
    headers: [SectionHeader<'a>; MAX_SECTIONS],
    count: usize,
}

impl<'a> ParsedFormat<'a> {
    fn headers(&self) -> &[SectionHeader<'a>] {
        &self.headers[..self.count]
    }

    /// All sections, in order.
    pub(super) fn sections(&self) -> impl Iterator<Item = Section<'_, 'a>> {
        (0..self.count).map(|index| self.section(index))
    }

    /// The section at `index`, which must be below the number of sections.
    fn section(&self, index: usize) -> Section<'_, 'a> {
        let header = self.headers()[index];
        let start = match index {
            0 => 0,
            _ => self.headers[index - 1].end,
        };
        Section {
            color: header.color,
            condition: header.condition,
            kind: header.kind,
            tokens: &self.tokens.as_slice()[start..header.end],
        }
    }

    /// Whether the code formats numbers as dates or times: one of the first
    /// two sections has a date token.
    pub(crate) fn is_date(&self) -> bool {
        self.headers()
            .iter()
            .take(2)
            .any(|header| header.kind == SectionKind::Date)
    }

    /// Section that applies to text: the last one, if the code has all four
    /// sections or if that section contains `@`. Every other code shows text as
    /// it is.
    pub(crate) fn text_section(&self) -> Option<Section<'_, 'a>> {
        let last = self.section(self.count - 1);
        let is_for_text =
            self.count == MAX_SECTIONS || last.tokens.contains(&Token::TextPlaceholder);
        is_for_text.then_some(last)
    }

    /// Section that applies to `value`, and whether it formats the absolute
    /// value because the section itself stands for the sign.
    ///
    /// Conditions such as `[>100]` win over the sign-based choice. When none
    /// matches, the first section without a condition applies, or else the
    /// last section.
    pub(crate) fn section_for(&self, value: f64) -> (Section<'_, 'a>, bool) {
        let headers = self.headers();
        let last = headers.len() - 1;
        let negative = value < 0.0;
        if headers.iter().any(|header| header.condition.is_some()) {
            let index = headers
                .iter()
                .position(|header| {
                    header
                        .condition
                        .is_some_and(|(comparison, threshold)| comparison.matches(value, threshold))
                })
                .or_else(|| headers.iter().position(|header| header.condition.is_none()))
                .unwrap_or(last);
            let section = self.section(index);
            return (section, negative && section.presents_negative());
        }
        // A closing `@` section, as in `0.00;@`, applies to text only.
        let numeric = if last > 0 && headers[last].kind == SectionKind::Text {
            last
        } else {
            headers.len()
        };
        let index = match numeric {
            1 => return (self.section(0), false),
            _ if negative => 1,
            2 => 0,
            _ if value > 0.0 => 0,
            _ => 2,
        };
        (self.section(index), negative)
    }
}

/// Denominator of a fraction format.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Denominator {
    /// Spelled out, as in `?/16`.
    Fixed(u64),
    /// A fraction with a denominator up to this one.
    UpTo(u64),
}

/// Token positions of the parts of a fraction format such as `# ??/??`.
/// Digit tokens before `numerator` belong to the whole number.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct FractionLayout {
    pub(crate) numerator: Range<usize>,
    /// Whether the numerator is spelled out, as in `0 1/2`: it is shown as
    /// written, and only next to a fraction that does not round to zero.
    pub(crate) spelled_numerator: bool,
    pub(crate) bar: usize,
    pub(crate) denominator_tokens: Range<usize>,
    pub(crate) denominator: Denominator,
}

impl FractionLayout {
    /// Locates the first `/` with a numerator before it and a denominator after
    /// it, either of which may be separated from it by unquoted spaces. The
    /// numerator is a digit run, or a spelled-out number after the digit run of
    /// a whole number.
    pub(crate) fn find(tokens: &[Token<'_>]) -> Option<Self> {
        let bar = tokens
            .iter()
            .position(|token| matches!(token, Token::FractionBar))?;
        let is_space = |token: &&Token<'_>| matches!(token, Token::Literal(" "));
        let is_digit = |token: &&Token<'_>| matches!(token, Token::Digit(_));

        let before = &tokens[..bar];
        let end = bar - before.iter().rev().take_while(is_space).count();
        let spelled = spelled_numerator_len(&before[..end]);
        let length =
            spelled.unwrap_or_else(|| before[..end].iter().rev().take_while(is_digit).count());
        let start = end - length;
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
            let mut length = 0;
            let mut spelled = 0u64;
            for digit in tokens[first..].iter().map_while(spelled_digit) {
                length += 1;
                spelled = spelled.saturating_mul(10).saturating_add(digit);
            }
            let denominator = match spelled {
                1..=MAX_FIXED_DENOMINATOR => Denominator::Fixed(spelled),
                // Unusable as written: search as `?` does.
                _ => Denominator::UpTo(9),
            };
            (length, denominator)
        };
        (length > 0).then_some(FractionLayout {
            numerator: start..end,
            spelled_numerator: spelled.is_some(),
            bar,
            denominator_tokens: first..first + length,
            denominator,
        })
    }
}

/// Number of tokens of the spelled-out numerator, such as the `1` of `0 1/2`,
/// that `before` ends with. `None` without one or without a whole number before
/// it. A closing `0` is a placeholder: `0 10/16` shows 1.5 as `1 18/16`.
fn spelled_numerator_len(before: &[Token<'_>]) -> Option<usize> {
    if !matches!(before.last(), Some(Token::Literal(_))) {
        return None;
    }
    let run = before
        .iter()
        .rev()
        .take_while(|token| spelled_digit(token).is_some())
        .count();
    let run_start = before.len() - run;
    let start = run_start
        + before[run_start..]
            .iter()
            .position(|token| matches!(token, Token::Literal(_)))?;
    let whole = &before[..start];
    let is_whole_number = whole.iter().any(|token| matches!(token, Token::Digit(_)))
        && !whole.contains(&Token::DecimalPoint);
    is_whole_number.then_some(before.len() - start)
}

/// The digit that a token of a spelled-out number stands for.
pub(super) fn spelled_digit(token: &Token<'_>) -> Option<u64> {
    match token {
        Token::Digit(DigitKind::Zero) => Some(0),
        Token::Literal(text) => match text.as_bytes() {
            [digit @ b'1'..=b'9'] => Some(u64::from(digit - b'0')),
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
    Ok(parse_sections(code))
}

/// [`parse_format`] for a code of any length, whose tokens nobody renders.
pub(super) fn parse_sections(code: &str) -> ParsedFormat<'_> {
    let unused = SectionHeader {
        color: None,
        condition: None,
        kind: SectionKind::Number,
        end: 0,
    };
    let mut format = ParsedFormat {
        tokens: TokenBuffer::new(),
        headers: [unused; MAX_SECTIONS],
        count: 0,
    };
    let mut rest = Some(code);
    for header in &mut format.headers {
        let Some(text) = rest else {
            break;
        };
        (*header, rest) = scan_section(text, &mut format.tokens);
        format.count += 1;
    }
    format
}

/// Scans one section, appends its tokens to `tokens`, and returns its header
/// with the text after its `;`, if any.
fn scan_section<'a>(
    code: &'a str,
    tokens: &mut TokenBuffer<'a>,
) -> (SectionHeader<'a>, Option<&'a str>) {
    let start = tokens.as_slice().len();
    let mut color = None;
    let mut condition = None;
    let mut rest = code;
    let mut remaining = None;
    // Whether a `]` can follow, so that many a `[` does not search the text again.
    let mut may_close = true;
    // Whether the last token is a second or an elapsed second.
    let mut after_seconds = false;
    while let Some((ch, symbol, after)) = split_first_char(rest) {
        rest = after;
        let token = match ch {
            ';' => {
                remaining = Some(after);
                break;
            }
            '"' => {
                let (text, after_quote) = after.split_once('"').unwrap_or((after, ""));
                rest = after_quote;
                if text.is_empty() {
                    continue;
                }
                Token::Literal(text)
            }
            '\\' | '_' | '*' => {
                let Some((target, target_text, after_target)) = split_first_char(after) else {
                    tokens.push(Token::Literal(symbol));
                    break;
                };
                rest = after_target;
                match ch {
                    '_' => Token::Pad(target),
                    '*' => Token::Fill(target),
                    _ => Token::Literal(target_text),
                }
            }
            '[' => match may_close.then(|| after.split_once(']')).flatten() {
                None => {
                    may_close = false;
                    Token::Literal(symbol)
                }
                Some((group, after_group)) => {
                    rest = after_group;
                    match BracketGroup::parse(group) {
                        BracketGroup::Elapsed(unit, width) => {
                            Token::Date(DatePart::Elapsed(unit, width))
                        }
                        BracketGroup::Currency(text) if !text.is_empty() => Token::Literal(text),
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
            },
            '0' => Token::Digit(DigitKind::Zero),
            '#' => Token::Digit(DigitKind::Hash),
            '?' => Token::Digit(DigitKind::Space),
            '.' if after_seconds && after.starts_with('0') => {
                // Zeros beyond the first 255 stay literal zeros.
                let width = u8::try_from(leading_run(after, b'0')).unwrap_or(u8::MAX);
                rest = &after[usize::from(width)..];
                Token::Date(DatePart::FractionalSecond(width))
            }
            '.' => Token::DecimalPoint,
            ',' => Token::GroupSeparator,
            '%' => Token::Percent,
            '/' => Token::FractionBar,
            '@' => Token::TextPlaceholder,
            _ => {
                let (token, after_token) = scan_letter(symbol, after);
                rest = after_token;
                token
            }
        };
        after_seconds = matches!(
            token,
            Token::Date(DatePart::Second(_) | DatePart::Elapsed(ElapsedUnit::Seconds, _))
        );
        tokens.push(token);
    }
    let tokens = tokens.as_mut_slice();
    let header = SectionHeader {
        color,
        condition,
        kind: settle(&mut tokens[start..]),
        end: tokens.len(),
    };
    (header, remaining)
}

/// Token that starts with `symbol`, a character without special syntax, and
/// the text after it.
fn scan_letter<'a>(symbol: &'a str, after: &'a str) -> (Token<'a>, &'a str) {
    let literal = (Token::Literal(symbol), after);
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
    let more = leading_run(after, letter);
    let width = u8::try_from(more + 1).unwrap_or(u8::MAX);
    (Token::Date(part(width)), &after[more..])
}

/// Meaning of a `[...]` group.
pub(super) enum BracketGroup<'a> {
    Color,
    Condition(Comparison, f64),
    Elapsed(ElapsedUnit, u8),
    /// `[$text-lcid]`; the text may be empty, as in `[$-409]`.
    Currency(&'a str),
    /// Not interpreted, such as `[DBNum1]`.
    Other,
}

impl<'a> BracketGroup<'a> {
    pub(super) fn parse(group: &'a str) -> Self {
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
        let Some(first) = group.bytes().next() else {
            return BracketGroup::Other;
        };
        let unit = match first.to_ascii_lowercase() {
            b'h' => ElapsedUnit::Hours,
            b'm' => ElapsedUnit::Minutes,
            b's' => ElapsedUnit::Seconds,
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
    let mut after_hour = false;
    // The previous date token, when it is a month that a second would change.
    let mut month = None;
    for i in 0..tokens.len() {
        let Token::Date(part) = tokens[i] else {
            continue;
        };
        if let Some((index, width)) = month.take() {
            if matches!(
                part,
                DatePart::Second(_) | DatePart::Elapsed(ElapsedUnit::Seconds, _)
            ) {
                tokens[index] = Token::Date(DatePart::Minute(width));
            }
        }
        if let DatePart::Month(width @ 1..=2) = part {
            if after_hour {
                tokens[i] = Token::Date(DatePart::Minute(width));
            } else {
                month = Some((i, width));
            }
        }
        after_hour = matches!(
            part,
            DatePart::Hour(_) | DatePart::Elapsed(ElapsedUnit::Hours, _)
        );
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
                Token::Literal(",")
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
            *token = Token::Literal(token.literal_text());
        }
    }
}

/// Splits off the first character: the character, its text, and the rest.
pub(super) fn split_first_char(text: &str) -> Option<(char, &str, &str)> {
    let first = text.chars().next()?;
    let (symbol, rest) = text.split_at(first.len_utf8());
    Some((first, symbol, rest))
}

/// Length of the run of the ASCII character `letter`, in either case, that
/// `text` starts with.
fn leading_run(text: &str, letter: u8) -> usize {
    text.bytes()
        .take_while(|byte| byte.eq_ignore_ascii_case(&letter))
        .count()
}

/// `text` without the ASCII `prefix`, compared case-insensitively.
pub(super) fn strip_prefix_ignore_case<'a>(text: &'a str, prefix: &str) -> Option<&'a str> {
    let head = text.get(..prefix.len())?;
    head.eq_ignore_ascii_case(prefix)
        .then(|| &text[prefix.len()..])
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Calls `check` with the first section of `code`.
    fn with_section<T>(code: &str, check: impl FnOnce(Section<'_, '_>) -> T) -> T {
        check(parse_format(code).unwrap().section(0))
    }

    #[test]
    fn sections_split_only_at_bare_semicolons() {
        let count = |code| parse_format(code).unwrap().headers().len();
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
            with_section(code, |section| {
                assert_eq!(section.color, color, "{code}");
                assert_eq!(section.tokens, [zero()], "{code}");
            });
        }
        for (code, text) in [("[$USD]0", "USD"), ("[$$-409]0", "$"), ("[0", "[")] {
            with_section(code, |section| {
                assert_eq!(section.tokens, [Token::Literal(text), zero()], "{code}");
            });
        }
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
        assert_eq!(
            with_section("[Red][>100]0.00", |section| section.condition),
            Some((Comparison::Greater, 100.0))
        );
        assert!(Comparison::Greater.matches(150.0, 100.0));
        assert!(!Comparison::Greater.matches(100.0, 100.0));
    }

    #[test]
    fn commas_group_scale_or_stay_literal() {
        let commas = |code| {
            with_section(code, |section| {
                let count =
                    |wanted: Token<'_>| section.tokens.iter().filter(|t| **t == wanted).count();
                (
                    count(Token::GroupSeparator),
                    count(Token::Scale),
                    count(Token::Literal(",")),
                )
            })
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
            ("0 1/2", SectionKind::Fraction),
            ("1/2", SectionKind::Number),
            ("0.0 1/2", SectionKind::Number),
            ("0.0E+0", SectionKind::Scientific),
            ("yyyy-mm-dd", SectionKind::Date),
            ("[s]", SectionKind::Date),
            ("h 0 ?/?", SectionKind::Date),
            ("\"x: \"@", SectionKind::Text),
        ] {
            assert_eq!(with_section(code, |section| section.kind), kind, "{code}");
        }
    }

    #[test]
    fn long_codes_spill_to_the_heap_in_order() {
        for length in [INLINE_TOKENS - 1, INLINE_TOKENS, INLINE_TOKENS + 1, 200] {
            let code = format!("{};#", "0".repeat(length));
            let format = parse_format(&code).unwrap();
            let zeros = vec![Token::Digit(DigitKind::Zero); length];
            assert_eq!(format.section(0).tokens, zeros);
            assert_eq!(format.section(1).tokens, [Token::Digit(DigitKind::Hash)]);
        }
        for id in 0..50 {
            let code = crate::numfmt::builtin_format_code(id).unwrap_or_default();
            assert!(parse_format(code).unwrap().tokens.spilled.is_empty());
        }
    }

    #[test]
    fn length_bound_is_inclusive() {
        let longest = "0".repeat(MAX_FORMAT_CODE_LEN);
        assert!(parse_format(&longest).is_ok());
        assert!(parse_format(&format!("{longest}0")).is_err());
    }
}
