//! Rendering of numeric, scientific, fraction, General, and text sections.

use super::digits::{decimal_exponent, fixed_digits};
use super::tokens::{Denominator, DigitKind, FractionLayout, Section, SectionKind, Token};

/// Most characters, sign excluded, that General uses for a number.
const GENERAL_WIDTH: i32 = 11;

/// Text of `value` in the General format: at most 11 characters besides the
/// sign, in scientific notation for 12 or more integer digits and for
/// magnitudes below 0.0001.
pub(super) fn format_general(value: f64) -> String {
    if !value.is_finite() {
        return value.to_string();
    }
    let exponent = decimal_exponent(value);
    let mut text = String::new();
    if value < 0.0 {
        text.push('-');
    }
    if (-4..GENERAL_WIDTH).contains(&exponent) {
        // One integer digit at least, and one character for the point.
        let decimals = (GENERAL_WIDTH - 2 - exponent.max(0)).max(0);
        let (integer, fraction) = fixed_digits(value, decimals as usize);
        if integer.len() <= GENERAL_WIDTH as usize {
            push_trimmed(&mut text, &integer, &fraction);
            return text;
        }
    }
    let mut exponent = exponent;
    let mut decimals = if exponent.abs() < 100 { 5 } else { 4 };
    let (mut integer, mut fraction) = scaled_digits(value, i64::from(-exponent), decimals);
    if integer.len() > 1 {
        exponent += 1;
        if exponent.abs() >= 100 {
            decimals = 4;
        }
        (integer, fraction) = scaled_digits(value, i64::from(-exponent), decimals);
    }
    push_trimmed(&mut text, &integer, &fraction);
    let sign = if exponent < 0 { '-' } else { '+' };
    text.push_str(&format!("E{sign}{:02}", exponent.unsigned_abs()));
    text
}

/// Appends a decimal number without trailing fraction zeros.
fn push_trimmed(out: &mut String, integer: &str, fraction: &str) {
    out.push_str(integer);
    let fraction = fraction.trim_end_matches('0');
    if !fraction.is_empty() {
        out.push('.');
        out.push_str(fraction);
    }
}

/// Renders `value` through a section that is not a date. A negative value
/// puts `-` before the first token.
pub(super) fn format_section(value: f64, section: &Section<'_>) -> String {
    let mut out = String::new();
    if section.kind == SectionKind::Text {
        push_general(&mut out, value, section);
        return out;
    }
    if value < 0.0 && !section.tokens.is_empty() {
        out.push('-');
    }
    match section.kind {
        SectionKind::Scientific => push_scientific(&mut out, value, &section.tokens),
        SectionKind::Fraction => {
            if !push_fraction(&mut out, value.abs(), &section.tokens) {
                return format_general(value);
            }
        }
        SectionKind::Number => push_number(&mut out, value, &section.tokens),
        SectionKind::General | SectionKind::Text | SectionKind::Date => {
            push_general(&mut out, value.abs(), section);
        }
    }
    out
}

/// Writes the General text of `value` at each `General` or `@` token.
fn push_general(out: &mut String, value: f64, section: &Section<'_>) {
    for token in &section.tokens {
        match token {
            Token::General | Token::TextPlaceholder => out.push_str(&format_general(value)),
            other => out.push_str(other.literal_text()),
        }
    }
}

/// Digits of `|value| * 10^power` rounded to `decimals` places, without
/// leading integer zeros. The scaling moves the decimal point instead of
/// multiplying, so it neither overflows nor adds rounding noise.
fn scaled_digits(value: f64, power: i64, decimals: usize) -> (String, String) {
    let places = decimals as i64 + power;
    let mut digits = match usize::try_from(places) {
        Ok(places) => {
            let (integer, fraction) = fixed_digits(value, places);
            integer + &fraction
        }
        Err(_) => {
            let divisor = 10f64.powi(i32::try_from(-places).unwrap_or(i32::MAX));
            fixed_digits(value / divisor, 0).0
        }
    };
    if digits.len() < decimals {
        digits.insert_str(0, &"0".repeat(decimals - digits.len()));
    }
    let fraction = digits.split_off(digits.len() - decimals);
    (digits.trim_start_matches('0').to_string(), fraction)
}

/// Number of tokens in `tokens` that equal `wanted`.
fn count(tokens: &[Token<'_>], wanted: &Token<'_>) -> usize {
    tokens.iter().filter(|token| *token == wanted).count()
}

/// Number of digit placeholders in `tokens`.
fn count_digits(tokens: &[Token<'_>]) -> usize {
    tokens
        .iter()
        .filter(|token| matches!(token, Token::Digit(_)))
        .count()
}

/// Index of the decimal point, or the end of `tokens` without one.
fn point_index(tokens: &[Token<'_>]) -> usize {
    tokens
        .iter()
        .position(|token| *token == Token::DecimalPoint)
        .unwrap_or(tokens.len())
}

/// Power of ten that the `%` and scaling `,` tokens multiply the value by.
fn display_power(tokens: &[Token<'_>]) -> i64 {
    2 * count(tokens, &Token::Percent) as i64 - 3 * count(tokens, &Token::Scale) as i64
}

/// Places integer digits on a known number of placeholders, aligned to the
/// right. The first placeholder also takes the digits that do not fit.
struct IntegerPlacer<'d> {
    digits: &'d [u8],
    /// Placeholders not reached yet.
    remaining: usize,
    grouped: bool,
    started: bool,
    /// A `0` placeholder was passed: every later position shows a digit.
    zero_seen: bool,
}

impl<'d> IntegerPlacer<'d> {
    /// `digits` has no leading zeros; the empty string stands for zero.
    fn new(digits: &'d str, placeholders: usize, grouped: bool) -> Self {
        IntegerPlacer {
            digits: digits.as_bytes(),
            remaining: placeholders,
            grouped,
            started: false,
            zero_seen: false,
        }
    }

    /// Writes what the next placeholder shows.
    fn place(&mut self, kind: DigitKind, out: &mut String) {
        self.push_surplus(out);
        self.remaining = self.remaining.saturating_sub(1);
        self.zero_seen |= kind == DigitKind::Zero;
        let position = self.remaining;
        if position < self.digits.len() || self.zero_seen {
            self.push_digit(position, out);
        } else if kind == DigitKind::Space {
            out.push(' ');
            if self.is_group_end(position) {
                out.push(' ');
            }
        }
    }

    /// Writes the digits left of all placeholders, once. Called on its own
    /// where a number has no integer placeholder.
    fn push_surplus(&mut self, out: &mut String) {
        if !std::mem::replace(&mut self.started, true) {
            for position in (self.remaining..self.digits.len()).rev() {
                self.push_digit(position, out);
            }
        }
    }

    /// Writes the digit at `position`, counted from the right, and the
    /// thousands separator after it.
    fn push_digit(&self, position: usize, out: &mut String) {
        let index = self.digits.len().checked_sub(position + 1);
        let digit = index.map_or(b'0', |index| self.digits[index]);
        out.push(char::from(digit));
        if self.is_group_end(position) {
            out.push(',');
        }
    }

    fn is_group_end(&self, position: usize) -> bool {
        self.grouped && position > 0 && position.is_multiple_of(3)
    }
}

/// Places fraction digits on their placeholders from left to right.
struct FractionPlacer<'d> {
    digits: &'d [u8],
    /// Digits that show whatever their placeholder: up to the last nonzero
    /// digit or the last `0` placeholder.
    significant: usize,
    next: usize,
}

impl<'d> FractionPlacer<'d> {
    /// `digits` holds one digit per placeholder in `tokens`.
    fn new(digits: &'d str, tokens: &[Token<'_>]) -> Self {
        let zeros = tokens
            .iter()
            .rposition(|token| *token == Token::Digit(DigitKind::Zero))
            .map_or(0, |last| count_digits(&tokens[..=last]));
        FractionPlacer {
            digits: digits.as_bytes(),
            significant: zeros.max(digits.trim_end_matches('0').len()),
            next: 0,
        }
    }

    /// Writes what the next placeholder shows.
    fn place(&mut self, kind: DigitKind, out: &mut String) {
        if self.next < self.significant {
            out.push(char::from(self.digits[self.next]));
        } else if kind == DigitKind::Space {
            out.push(' ');
        }
        self.next += 1;
    }
}

/// Writes a decimal number over the placeholders of `tokens`, which holds no
/// exponent. `digits` are its integer and fraction digits; `leads` is whether
/// the integer digits show even without a placeholder or decimal point.
fn push_decimal(out: &mut String, digits: &(String, String), tokens: &[Token<'_>], leads: bool) {
    let (whole, fraction) = tokens.split_at(point_index(tokens));
    let grouped = tokens.contains(&Token::GroupSeparator);
    let mut integer = IntegerPlacer::new(&digits.0, count_digits(whole), grouped);
    for token in whole {
        match token {
            Token::Digit(kind) => integer.place(*kind, out),
            Token::GroupSeparator | Token::Scale => {}
            other => out.push_str(other.literal_text()),
        }
    }
    if leads || !fraction.is_empty() {
        integer.push_surplus(out);
    }
    let mut decimals = FractionPlacer::new(&digits.1, fraction);
    for token in fraction {
        match token {
            Token::Digit(kind) => decimals.place(*kind, out),
            Token::GroupSeparator | Token::Scale => {}
            other => out.push_str(other.literal_text()),
        }
    }
}

fn push_number(out: &mut String, value: f64, tokens: &[Token<'_>]) {
    let decimals = count_digits(&tokens[point_index(tokens)..]);
    let digits = scaled_digits(value, display_power(tokens), decimals);
    push_decimal(out, &digits, tokens, false);
}

/// Writes the mantissa and the exponent. The exponent is a multiple of the
/// number of integer placeholders, so `##0.0E+0` gives engineering notation.
fn push_scientific(out: &mut String, value: f64, tokens: &[Token<'_>]) {
    let marker = tokens
        .iter()
        .position(|token| matches!(token, Token::Exponent { .. }))
        .unwrap_or(tokens.len());
    let (mantissa, rest) = tokens.split_at(marker);
    let point = point_index(mantissa);
    let decimals = count_digits(&mantissa[point..]);
    let step = count_digits(&mantissa[..point]).max(1);
    let step_power = i64::try_from(step).unwrap_or(1);
    let power = display_power(tokens);

    let mut exponent = 0;
    if value != 0.0 {
        let first = i64::from(decimal_exponent(value)) + power;
        exponent = first.div_euclid(step_power) * step_power;
    }
    let mut digits = scaled_digits(value, power - exponent, decimals);
    if digits.0.len() > step {
        // Rounding carried into a new digit, as in 9.99 to 10.0.
        exponent += step_power;
        digits = scaled_digits(value, power - exponent, decimals);
    }
    push_decimal(out, &digits, mantissa, true);

    let Some((Token::Exponent { always_sign }, rest)) = rest.split_first() else {
        return;
    };
    out.push('E');
    if exponent < 0 {
        out.push('-');
    } else if *always_sign {
        out.push('+');
    }
    let exponent = exponent.unsigned_abs().to_string();
    let mut placer = IntegerPlacer::new(&exponent, count_digits(rest), false);
    if count_digits(rest) == 0 {
        placer.push_surplus(out);
    }
    for token in rest {
        match token {
            Token::Digit(kind) => placer.place(*kind, out),
            other => out.push_str(other.literal_text()),
        }
    }
}

/// Writes `value`, which is not negative, as a fraction. Returns `false` and
/// writes nothing when the value is too large to have a fraction.
fn push_fraction(out: &mut String, value: f64, tokens: &[Token<'_>]) -> bool {
    let Some(layout) = FractionLayout::find(tokens) else {
        return false;
    };
    let value = value * 10f64.powi(i32::try_from(display_power(tokens)).unwrap_or(i32::MAX));
    // From 10^15 on, 15 significant digits leave no fraction.
    if value >= 1e15 {
        return false;
    }
    let mut whole = value.trunc() as u64;
    let (mut numerator, denominator) = match layout.denominator {
        Denominator::Fixed(fixed) => ((value.fract() * fixed as f64).round() as u64, fixed),
        Denominator::UpTo(limit) => best_fraction(value.fract(), limit),
    };
    if numerator == denominator {
        whole += 1;
        numerator = 0;
    }

    let whole_tokens = &tokens[..layout.numerator.start];
    let whole_digits = count_digits(whole_tokens);
    let mixed = whole_digits > 0;
    // A whole part up to 10^15 times a five-digit denominator exceeds `u64`.
    let mut numerator = u128::from(numerator);
    if !mixed {
        numerator += u128::from(whole) * u128::from(denominator);
    }
    let whole_text = match whole {
        0 if numerator > 0 => String::new(),
        _ => whole.to_string(),
    };
    let grouped = whole_tokens.contains(&Token::GroupSeparator);
    let mut placer = IntegerPlacer::new(&whole_text, whole_digits, grouped);
    // A whole number leaves the width of the fraction blank.
    let blank = if mixed && numerator == 0 {
        let last = whole_tokens
            .iter()
            .rposition(|token| matches!(token, Token::Digit(_)));
        last.map_or(0, |last| last + 1)..layout.denominator_tokens.end
    } else {
        0..0
    };
    for (i, token) in whole_tokens.iter().enumerate() {
        match token {
            _ if blank.contains(&i) => push_blank(out, token),
            Token::Digit(kind) => placer.place(*kind, out),
            Token::GroupSeparator => {}
            other => out.push_str(other.literal_text()),
        }
    }
    let fraction = layout.numerator.start..layout.denominator_tokens.end;
    if blank.is_empty() {
        let numerator = numerator.to_string();
        push_ratio(out, &numerator, denominator, tokens, &layout);
    } else {
        for token in &tokens[fraction.clone()] {
            push_blank(out, token);
        }
    }
    for token in &tokens[fraction.end..] {
        out.push_str(token.literal_text());
    }
    true
}

/// Writes the numerator, the bar, and the denominator. The numerator is
/// aligned to the right of its placeholders and the denominator to the left.
fn push_ratio(
    out: &mut String,
    numerator: &str,
    denominator: u64,
    tokens: &[Token<'_>],
    layout: &FractionLayout,
) {
    let mut placer = IntegerPlacer::new(numerator, layout.numerator.len(), false);
    for token in &tokens[layout.numerator.start..layout.denominator_tokens.start] {
        match token {
            Token::Digit(kind) => placer.place(*kind, out),
            other => out.push_str(other.literal_text()),
        }
    }
    let text = denominator.to_string();
    let placeholders = &tokens[layout.denominator_tokens.clone()];
    // A spelled-out denominator starts with a literal digit and has no width
    // to fill.
    if !matches!(placeholders.first(), Some(Token::Digit(_))) {
        out.push_str(&text);
        return;
    }
    let zeros = count(placeholders, &Token::Digit(DigitKind::Zero));
    let spaces = count(placeholders, &Token::Digit(DigitKind::Space));
    let padding = zeros.saturating_sub(text.len());
    out.push_str(&"0".repeat(padding));
    out.push_str(&text);
    let blanks = (zeros + spaces).saturating_sub(padding + text.len());
    out.push_str(&" ".repeat(blanks));
}

/// Writes as many spaces as `token` takes up.
fn push_blank(out: &mut String, token: &Token<'_>) {
    out.extend(token.literal_text().chars().map(|_| ' '));
}

/// Closest fraction to `value`, which is in `0.0..1.0`, with a denominator up
/// to `limit`; among equally close ones, the smallest denominator.
fn best_fraction(value: f64, limit: u64) -> (u64, u64) {
    let mut best = (0, 1);
    let mut best_error = value;
    for denominator in 1..=limit {
        if best_error < 1e-10 {
            break;
        }
        let numerator = (value * denominator as f64).round();
        let error = (value - numerator / denominator as f64).abs();
        if error < best_error {
            best_error = error;
            best = (numerator as u64, denominator);
        }
    }
    best
}
