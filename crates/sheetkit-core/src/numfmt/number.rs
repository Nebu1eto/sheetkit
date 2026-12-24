//! Rendering of numeric, scientific, fraction, General, and text sections.

use std::ops::Range;

use super::digits::{decimal_exponent, Digits, SIGNIFICANT_DIGITS};
use super::tokens::{
    spelled_digit, Denominator, DigitKind, FractionLayout, Section, SectionKind, Token,
};

/// Most characters, sign excluded, that General uses for a number.
const GENERAL_WIDTH: i32 = 11;

/// Most decimals of a number below 0.0001 that General writes without an
/// exponent.
const GENERAL_SMALL_DECIMALS: i32 = 9;

/// Text of a finite `value` in the General format: at most 11 characters
/// besides the sign, in scientific notation for 12 or more integer digits and
/// for magnitudes below 0.0001 that need more than 9 decimals. Other values
/// give Rust's text.
pub(super) fn format_general(value: f64) -> String {
    if !value.is_finite() {
        return value.to_string();
    }
    let mut text = String::with_capacity(GENERAL_WIDTH as usize + 1);
    push_general_number(&mut text, value);
    text
}

/// Appends the General text of a finite `value`.
fn push_general_number(out: &mut String, value: f64) {
    let mut exponent = decimal_exponent(value);
    if value < 0.0 {
        out.push('-');
    }
    if (-4..GENERAL_WIDTH).contains(&exponent) {
        // One integer digit at least, and one character for the point.
        let decimals = (GENERAL_WIDTH - 2 - exponent.max(0)).max(0) as usize;
        let digits = Digits::scaled(value, decimals as i64);
        if digits.len() <= decimals + GENERAL_WIDTH as usize {
            push_trimmed(out, &digits, decimals);
            return;
        }
    }
    if (-GENERAL_SMALL_DECIMALS..-4).contains(&exponent) {
        // All 15 digits, to count the decimals that the number needs.
        let places = SIGNIFICANT_DIGITS as i32 - 1 - exponent;
        let digits = Digits::scaled(value, i64::from(places));
        let zeros = digits.trailing_zeros().unwrap_or(0) as i32;
        if places - zeros <= GENERAL_SMALL_DECIMALS {
            push_trimmed(out, &digits, places as usize);
            return;
        }
    }
    let scaled = |exponent: i32| {
        let decimals = if exponent.abs() < 100 { 5 } else { 4 };
        let digits = Digits::scaled(value, decimals as i64 - i64::from(exponent));
        (digits, decimals)
    };
    let (mut digits, mut decimals) = scaled(exponent);
    if digits.len() > decimals + 1 {
        exponent += 1;
        (digits, decimals) = scaled(exponent);
    }
    push_trimmed(out, &digits, decimals);
    out.push('E');
    out.push(if exponent < 0 { '-' } else { '+' });
    push_padded(out, u64::from(exponent.unsigned_abs()), 2);
}

/// Appends `digits`, whose last `decimals` ones are the fraction, without
/// trailing fraction zeros.
fn push_trimmed(out: &mut String, digits: &Digits, decimals: usize) {
    for position in (decimals..digits.len().max(decimals + 1)).rev() {
        out.push(char::from(digits.digit(position)));
    }
    let zeros = digits.trailing_zeros().unwrap_or(decimals);
    if zeros < decimals {
        out.push('.');
        for position in (zeros..decimals).rev() {
            out.push(char::from(digits.digit(position)));
        }
    }
}

/// Appends `value` with zeros up to `width` digits.
pub(super) fn push_padded(out: &mut String, value: u64, width: u8) {
    let digits = Digits::integer(u128::from(value));
    push_repeated(out, '0', usize::from(width).saturating_sub(digits.len()));
    digits.push_to(out);
}

/// Appends `ch` `count` times.
fn push_repeated(out: &mut String, ch: char, count: usize) {
    out.extend(std::iter::repeat_n(ch, count));
}

/// Appends `value` as rendered through a section that is not a date. A negative
/// value puts `-` before the first token, except that a decimal number that
/// rounds to zero has no sign.
pub(super) fn push_section(out: &mut String, value: f64, section: &Section<'_, '_>) {
    let tokens = section.tokens;
    match section.kind {
        // A number shows once, without the literals around the `@`.
        SectionKind::Text => return push_general_number(out, value),
        SectionKind::Fraction => return push_fraction(out, value, tokens),
        SectionKind::Number => return push_number(out, value, tokens),
        _ => {}
    }
    if value < 0.0 && !tokens.is_empty() {
        out.push('-');
    }
    match section.kind {
        SectionKind::Scientific => push_scientific(out, value, tokens),
        _ => push_general(out, value.abs(), tokens),
    }
}

/// Writes the General text of `value` at each `General` token.
fn push_general(out: &mut String, value: f64, tokens: &[Token<'_>]) {
    for token in tokens {
        match token {
            Token::General => push_general_number(out, value),
            other => out.push_str(other.literal_text()),
        }
    }
}

/// The text `value` as rendered through a text section: `value` at each `@` or
/// `General` token between the literal text of the others. `None` when the
/// result is longer than `max_len` bytes.
pub(super) fn text_through(value: &str, tokens: &[Token<'_>], max_len: usize) -> Option<String> {
    let piece = |token| match token {
        &Token::General | &Token::TextPlaceholder => value,
        other => other.literal_text(),
    };
    let len: usize = tokens.iter().map(|token| piece(token).len()).sum();
    (len <= max_len).then(|| tokens.iter().map(piece).collect())
}

/// Number of digit placeholders in `tokens`.
fn count_digits(tokens: &[Token<'_>]) -> usize {
    tokens
        .iter()
        .filter(|token| matches!(token, Token::Digit(_)))
        .count()
}

/// Whether `tokens` group the integer digits by thousands.
fn is_grouped(tokens: &[Token<'_>]) -> bool {
    tokens
        .iter()
        .any(|token| matches!(token, Token::GroupSeparator))
}

/// Power of ten that the `%` and scaling `,` tokens multiply the value by.
fn display_power(tokens: &[Token<'_>]) -> i64 {
    tokens
        .iter()
        .map(|token| match token {
            Token::Percent => 2,
            Token::Scale => -3,
            _ => 0,
        })
        .sum()
}

/// What tokens without an exponent say about a decimal number.
struct DecimalLayout {
    /// Index of the decimal point, or the number of tokens without one.
    point: usize,
    /// Placeholders left of the point.
    integers: usize,
    /// Placeholders right of the point.
    decimals: usize,
    /// Placeholders right of the point up to the last `0`.
    required_decimals: usize,
    grouped: bool,
    /// See [`display_power`].
    power: i64,
}

impl DecimalLayout {
    /// Reads all of it in one pass.
    fn new(tokens: &[Token<'_>]) -> Self {
        let mut layout = DecimalLayout {
            point: tokens.len(),
            integers: 0,
            decimals: 0,
            required_decimals: 0,
            grouped: false,
            power: 0,
        };
        for (i, token) in tokens.iter().enumerate() {
            match token {
                Token::Digit(_) if layout.point == tokens.len() => layout.integers += 1,
                Token::Digit(kind) => {
                    layout.decimals += 1;
                    if *kind == DigitKind::Zero {
                        layout.required_decimals = layout.decimals;
                    }
                }
                Token::DecimalPoint => layout.point = layout.point.min(i),
                Token::GroupSeparator => layout.grouped = true,
                Token::Percent => layout.power += 2,
                Token::Scale => layout.power -= 3,
                _ => {}
            }
        }
        layout
    }
}

/// Places integer digits on a known number of placeholders, aligned to the
/// right. The first placeholder also takes the digits that do not fit.
struct IntegerPlacer<'d> {
    digits: &'d Digits,
    /// Digits at the right that belong to the fraction.
    decimals: usize,
    /// Number of integer digits.
    len: usize,
    /// Placeholders not reached yet.
    remaining: usize,
    grouped: bool,
    started: bool,
    /// A `0` placeholder was passed: every later position shows a digit.
    zero_seen: bool,
}

impl<'d> IntegerPlacer<'d> {
    /// Places `digits` without the last `decimals` ones. No digits stand for
    /// zero.
    fn new(digits: &'d Digits, decimals: usize, placeholders: usize, grouped: bool) -> Self {
        IntegerPlacer {
            digits,
            decimals,
            len: digits.len().saturating_sub(decimals),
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
        if position < self.len || self.zero_seen {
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
            for position in (self.remaining..self.len).rev() {
                self.push_digit(position, out);
            }
        }
    }

    /// Writes the digit at `position`, counted from the right, and the
    /// thousands separator after it.
    fn push_digit(&self, position: usize, out: &mut String) {
        out.push(char::from(self.digits.digit(position + self.decimals)));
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
    digits: &'d Digits,
    /// Placeholders not reached yet, which is also how many digits are left.
    remaining: usize,
    /// Digits at the right that only a `?` placeholder shows, as a space: the
    /// zeros after both the last nonzero digit and the last `0` placeholder.
    insignificant: usize,
}

impl<'d> FractionPlacer<'d> {
    fn new(digits: &'d Digits, layout: &DecimalLayout) -> Self {
        let zeros = digits.trailing_zeros().unwrap_or(layout.decimals);
        FractionPlacer {
            digits,
            remaining: layout.decimals,
            insignificant: zeros.min(layout.decimals - layout.required_decimals),
        }
    }

    /// Writes what the next placeholder shows.
    fn place(&mut self, kind: DigitKind, out: &mut String) {
        self.remaining = self.remaining.saturating_sub(1);
        if self.remaining >= self.insignificant {
            out.push(char::from(self.digits.digit(self.remaining)));
        } else if kind == DigitKind::Space {
            out.push(' ');
        }
    }
}

/// Writes a decimal number over the placeholders of `tokens`, which `layout`
/// describes. The last `layout.decimals` of `digits` are the fraction; `leads`
/// is whether the integer digits show even without a placeholder or decimal
/// point.
fn push_decimal(
    out: &mut String,
    digits: &Digits,
    tokens: &[Token<'_>],
    layout: &DecimalLayout,
    leads: bool,
) {
    let (whole, fraction) = tokens.split_at(layout.point);
    let mut integer = IntegerPlacer::new(digits, layout.decimals, layout.integers, layout.grouped);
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
    let mut decimals = FractionPlacer::new(digits, layout);
    for token in fraction {
        match token {
            Token::Digit(kind) => decimals.place(*kind, out),
            Token::GroupSeparator | Token::Scale => {}
            other => out.push_str(other.literal_text()),
        }
    }
}

/// Writes `value` rounded to the placeholders, with `-` before a negative one
/// that does not round to zero.
fn push_number(out: &mut String, value: f64, tokens: &[Token<'_>]) {
    let layout = DecimalLayout::new(tokens);
    let digits = Digits::scaled(value, layout.decimals as i64 + layout.power);
    let is_zero = digits.trailing_zeros().is_none();
    if value < 0.0 && !is_zero && !tokens.is_empty() {
        out.push('-');
    }
    push_decimal(out, &digits, tokens, &layout, false);
}

/// Writes the mantissa and the exponent. The exponent is a multiple of the
/// number of integer placeholders, so `##0.0E+0` gives engineering notation.
fn push_scientific(out: &mut String, value: f64, tokens: &[Token<'_>]) {
    let marker = tokens
        .iter()
        .position(|token| matches!(token, Token::Exponent { .. }))
        .unwrap_or(tokens.len());
    let (mantissa, rest) = tokens.split_at(marker);
    let layout = DecimalLayout::new(mantissa);
    let step = layout.integers.max(1);
    let step_power = i64::try_from(step).unwrap_or(1);
    let power = layout.power + display_power(rest);

    let mut exponent = 0;
    if value != 0.0 {
        let first = i64::from(decimal_exponent(value)) + power;
        exponent = first.div_euclid(step_power) * step_power;
    }
    let places = layout.decimals as i64 + power;
    let mut digits = Digits::scaled(value, places - exponent);
    if digits.len() > layout.decimals + step {
        // Rounding carried into a new digit, as in 9.99 to 10.0.
        exponent += step_power;
        digits = Digits::scaled(value, places - exponent);
    }
    push_decimal(out, &digits, mantissa, &layout, true);

    let Some((Token::Exponent { always_sign }, rest)) = rest.split_first() else {
        return;
    };
    out.push('E');
    if exponent < 0 {
        out.push('-');
    } else if *always_sign {
        out.push('+');
    }
    let exponent = Digits::integer(u128::from(exponent.unsigned_abs()));
    let placeholders = count_digits(rest);
    let mut placer = IntegerPlacer::new(&exponent, 0, placeholders, false);
    if placeholders == 0 {
        placer.push_surplus(out);
    }
    for token in rest {
        match token {
            Token::Digit(kind) => placer.place(*kind, out),
            other => out.push_str(other.literal_text()),
        }
    }
}

/// Writes `signed` as a fraction, or as General when it is too large to have
/// one.
fn push_fraction(out: &mut String, signed: f64, tokens: &[Token<'_>]) {
    let Some(layout) = FractionLayout::find(tokens) else {
        return push_general_number(out, signed);
    };
    let power = i32::try_from(display_power(tokens)).unwrap_or(i32::MAX);
    let value = signed.abs() * 10f64.powi(power);
    // From 10^15 on, 15 significant digits leave no fraction.
    if value >= 1e15 {
        return push_general_number(out, signed);
    }
    let mut whole = value.trunc() as u64;
    let (mut numerator, denominator) = match layout.denominator {
        Denominator::Fixed(fixed) => ((value.fract() * fixed as f64).round() as u64, fixed),
        Denominator::UpTo(limit) => last_convergent(value.fract(), limit),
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
    // A zero without a whole part, such as 0/8, has no sign.
    if signed < 0.0 && (mixed || numerator > 0) {
        out.push('-');
    }
    // A proper fraction has no whole part to show, not even a zero.
    let whole_text = Digits::integer(u128::from(whole));
    let hidden = usize::from(whole == 0 && numerator > 0);
    let grouped = is_grouped(whole_tokens);
    let mut placer = IntegerPlacer::new(&whole_text, hidden, whole_digits, grouped);
    // A whole number leaves the width of the fraction blank, unless a `0`
    // asks for the numerator. A fraction that is spelled out or has only `#` leaves
    // no width.
    let spelled = layout.spelled_numerator;
    let has_only = |range: &Range<usize>, wanted: fn(&Token<'_>) -> bool| {
        tokens[range.clone()].iter().all(wanted)
    };
    let is_hash = |token: &Token<'_>| matches!(token, Token::Digit(DigitKind::Hash));
    let only_hashes =
        has_only(&layout.numerator, is_hash) && has_only(&layout.denominator_tokens, is_hash);
    let is_fixed = matches!(layout.denominator, Denominator::Fixed(_));
    let leaves_width = !only_hashes && !(spelled && is_fixed);
    let shows_zero =
        !spelled && tokens[layout.numerator.clone()].contains(&Token::Digit(DigitKind::Zero));
    let blanks_fraction = mixed && numerator == 0 && !shows_zero;
    // Without a digit in front, the text before the numerator is blank.
    let blanks_separator =
        mixed && hidden > 0 && !whole_tokens.contains(&Token::Digit(DigitKind::Zero));
    let blank = if blanks_fraction || blanks_separator {
        let last = whole_tokens
            .iter()
            .rposition(|token| matches!(token, Token::Digit(_)));
        last.map_or(0, |last| last + 1)..whole_tokens.len()
    } else {
        0..0
    };
    // Text with a spelled-out digit, or before a fraction with only `#`, is left out
    // instead of blanked.
    let drops_blanks = if blanks_fraction {
        !leaves_width
    } else {
        only_hashes
            || whole_tokens[blank.clone()]
                .iter()
                .any(|token| spelled_digit(token).is_some())
    };
    for (i, token) in whole_tokens.iter().enumerate() {
        match token {
            _ if blank.contains(&i) => {
                if !drops_blanks {
                    push_blank(out, token);
                }
            }
            Token::Digit(kind) => placer.place(*kind, out),
            Token::GroupSeparator => {}
            other => out.push_str(other.literal_text()),
        }
    }
    let fraction = layout.numerator.start..layout.denominator_tokens.end;
    if !blanks_fraction {
        push_ratio(out, numerator, denominator, tokens, &layout);
    } else if leaves_width {
        for token in &tokens[fraction.clone()] {
            push_blank(out, token);
        }
    }
    for token in &tokens[fraction.end..] {
        out.push_str(token.literal_text());
    }
}

/// Writes the numerator, the bar, and the denominator. The numerator is
/// aligned to the right of its placeholders and the denominator to the left.
fn push_ratio(
    out: &mut String,
    numerator: u128,
    denominator: u64,
    tokens: &[Token<'_>],
    layout: &FractionLayout,
) {
    let numerator = Digits::integer(numerator);
    let mut placer = IntegerPlacer::new(&numerator, 0, layout.numerator.len(), false);
    for token in &tokens[layout.numerator.start..layout.denominator_tokens.start] {
        match token {
            Token::Digit(kind) if !layout.spelled_numerator => placer.place(*kind, out),
            other => out.push_str(other.literal_text()),
        }
    }
    let digits = Digits::integer(u128::from(denominator));
    let placeholders = &tokens[layout.denominator_tokens.clone()];
    // A spelled-out denominator starts with a literal digit and has no width
    // to fill.
    if !matches!(placeholders.first(), Some(Token::Digit(_))) {
        digits.push_to(out);
        return;
    }
    let count = |wanted: DigitKind| {
        placeholders
            .iter()
            .filter(|token| matches!(token, Token::Digit(kind) if *kind == wanted))
            .count()
    };
    let zeros = count(DigitKind::Zero);
    let spaces = count(DigitKind::Space);
    let padding = zeros.saturating_sub(digits.len());
    push_repeated(out, '0', padding);
    digits.push_to(out);
    push_repeated(
        out,
        ' ',
        (zeros + spaces).saturating_sub(padding + digits.len()),
    );
}

/// Writes as many spaces as `token` takes up.
fn push_blank(out: &mut String, token: &Token<'_>) {
    out.extend(token.literal_text().chars().map(|_| ' '));
}

/// The fraction that Excel shows for `value`, which is in `0.0..1.0`: the last
/// convergent of its continued fraction with a denominator up to `limit`. A
/// fraction between two convergents can be closer, but Excel does not use it, so
/// 0.14159 with two digits is 1/7 and not 14/99.
fn last_convergent(value: f64, limit: u64) -> (u64, u64) {
    /// A rest from which only rounding errors would follow.
    const NO_REST: f64 = 1e-10;
    let (mut before, mut last) = ((1, 0), (0, 1));
    let mut rest = value;
    // The denominators grow at least like the Fibonacci numbers, so a limit of
    // 9,999 takes at most 20 rounds. The numerators are never larger.
    while rest > NO_REST {
        let inverse = 1.0 / rest;
        let steps = inverse as u64;
        if steps > (limit - before.1) / last.1 {
            break;
        }
        let next = (before.0 + steps * last.0, before.1 + steps * last.1);
        (before, last) = (last, next);
        rest = inverse.fract();
    }
    last
}
