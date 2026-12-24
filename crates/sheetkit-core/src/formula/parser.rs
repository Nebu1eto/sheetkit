//! nom-based parser for Excel formula strings.
//!
//! The formula string does NOT include the leading `=` sign.
//!
//! Operator precedence (lowest to highest):
//! 1. Comparison (=, <>, <, <=, >, >=)
//! 2. Concatenation (&)
//! 3. Addition / Subtraction (+, -)
//! 4. Multiplication / Division (*, /)
//! 5. Exponentiation (^)
//! 6. Unary (+, -, @, %)
//! 7. Union (,), outside the arguments of a call
//! 8. Intersection (space)
//! 9. Range (:)
//! 10. Primary (literals, references, functions, calls, parens)

use std::borrow::Cow;

use nom::{
    branch::alt,
    bytes::complete::{tag, tag_no_case, take_while1},
    character::complete::{alpha1, char, multispace0, one_of},
    combinator::{map, opt, recognize, value},
    error::{ErrorKind, ParseError},
    sequence::{pair, terminated, tuple},
    IResult, InputLength, Parser,
};

use super::ast::{
    ArrayConstant, BinaryOperator, CellReference, Expr, ReferenceOperator, SheetSpan,
    TableReference, TableRows, UnaryOperator,
};
use super::budget::{FormulaBudget, FormulaLimits};
use super::functions;
use crate::cell::CellValue;
use crate::error::{Echo, Error, Result};
use crate::utils::cell_ref::{is_unquoted_sheet_name_char, reference_column, reference_row};
use crate::utils::constants::MAX_ROWS;

/// Parse an Excel formula string into an AST expression.
///
/// The input should NOT include the leading `=` sign.
///
/// # Errors
///
/// Returns an error if the formula string cannot be parsed, or if operators and
/// parentheses nest more than 1,024 levels in the expression, which is more than
/// [`evaluate`](super::evaluate) calculates.
pub fn parse_formula(input: &str) -> Result<Expr> {
    /// The caller copies, compares, and drops the tree with one call for each level.
    const MAX_LEVELS: u64 = 1_024;
    let limits = FormulaLimits::secure_default();
    let expr = parse_formula_with_budget(input, &FormulaBudget::for_parse(limits)?)?;
    // Each level takes at least one byte.
    if input.len() as u64 > MAX_LEVELS {
        let limits = FormulaLimits {
            per_formula_binary_chain_depth: MAX_LEVELS,
            ..limits
        };
        let budget = FormulaBudget::for_parse(limits)?;
        if let Err(error) = budget.check_binary_chain(expr.levels()) {
            expr.release();
            return Err(error);
        }
    }
    Ok(expr)
}

/// Parse a formula while charging an existing operation budget.
pub(crate) fn parse_formula_with_budget(input: &str, budget: &FormulaBudget) -> Result<Expr> {
    let input_bytes = input.len() as u64;
    budget.check_input(input_bytes)?;
    let trimmed = input.trim();
    if trimmed.is_empty() {
        return Err(Error::Internal("empty formula".to_string()));
    }
    let (tokens, nesting_depth, binary_operators) = lexical_metrics(trimmed);
    budget.check_nesting(nesting_depth)?;
    budget.check_binary_chain(binary_operators)?;
    budget.charge_lexical(input_bytes, tokens)?;

    match parse_expr(trimmed) {
        Ok(("", expr)) => {
            let (nodes, depth, binary_chain) = expr.structural_metrics();
            if let Err(error) = budget.charge_ast(nodes, depth, binary_chain) {
                expr.release();
                return Err(error);
            }
            Ok(expr)
        }
        Ok((remaining, expr)) => {
            expr.release();
            Err(Error::Internal(format!(
                "unexpected trailing input: {}",
                Echo(remaining)
            )))
        }
        Err(error) => {
            let input = match error {
                nom::Err::Error(error) | nom::Err::Failure(error) => error.input,
                nom::Err::Incomplete(_) => "",
            };
            Err(Error::Internal(format!(
                "formula parse error: unexpected input: {}",
                Echo(input)
            )))
        }
    }
}

/// Scan formula text once and return `(tokens, nesting_depth, binary_chain)`.
///
/// `nesting_depth` is an upper bound on the AST depth that
/// `Expr::structural_metrics` reports for the parsed formula, unless it holds
/// `@`, `#`, a reference operator, or a call of an expression. It counts
/// parentheses, unary prefixes, and postfix `%` along one combined path, so
/// interleaving them cannot multiply the real depth past the limit. Those
/// others are counted on the tree only: the parser does not recurse, so the
/// tokens bound its work.
fn lexical_metrics(input: &str) -> (u64, u64, u64) {
    // ASCII bytes are exactly the chars they encode, so the byte iterator
    // yields the same sequence without UTF-8 decoding.
    if input.is_ascii() {
        lexical_metrics_chars(input.bytes().map(char::from))
    } else {
        lexical_metrics_chars(input.chars())
    }
}

/// Highest frame index the lexical scan opens; a `(` at this frame still
/// adds depth but does not open a frame.
const MAX_LEXICAL_FRAME: usize = 128;

/// Frames kept inline before the lexical scan spills to the heap.
const INLINE_LEXICAL_FRAMES: usize = 16;

/// Lexical state of one parenthesized group (frame 0 is the whole formula).
#[derive(Clone, Copy)]
struct LexicalFrame {
    /// Binary operators chained so far in this frame.
    binary_chain: u64,
    /// Whether the next token starts an operand (a `+`/`-` is then unary).
    expects_operand: bool,
    /// Depth of an operand that starts fresh in this frame.
    operand_base: u64,
    /// Depth of the node that opened this frame.
    opener_depth: u64,
    /// Deepest node seen in this frame.
    peak: u64,
}

impl LexicalFrame {
    const ROOT: Self = Self {
        binary_chain: 0,
        expects_operand: true,
        operand_base: 1,
        opener_depth: 1,
        peak: 1,
    };

    /// Content of a slot that no `(` has opened yet. `FrameStack::open`
    /// writes a slot before any read, so this value is never observed; being
    /// all zero, the unopened slots are cleared rather than copied from a
    /// pattern on every scan.
    const UNOPENED: Self = Self {
        binary_chain: 0,
        expects_operand: false,
        operand_base: 0,
        opener_depth: 0,
        peak: 0,
    };
}

/// Frames `0..=MAX_LEXICAL_FRAME`: the first `INLINE_LEXICAL_FRAMES` in an
/// array of the scan's own frame, deeper ones in a vector allocated only
/// when a formula nests that deep. Borrowing the array lets it be cleared
/// where it lives instead of being built elsewhere and copied.
struct FrameStack<'f> {
    inline: &'f mut [LexicalFrame; INLINE_LEXICAL_FRAMES],
    spill: Vec<LexicalFrame>,
}

impl FrameStack<'_> {
    /// Returns frame `index`, which must be frame 0 or an opened frame.
    #[inline]
    fn at(&mut self, index: usize) -> &mut LexicalFrame {
        if index < INLINE_LEXICAL_FRAMES {
            &mut self.inline[index]
        } else {
            &mut self.spill[index - INLINE_LEXICAL_FRAMES]
        }
    }

    /// Sets frame `index`, one above the current frame, to `frame`.
    #[inline]
    fn open(&mut self, index: usize, frame: LexicalFrame) {
        if index < INLINE_LEXICAL_FRAMES {
            self.inline[index] = frame;
        } else {
            let spilled = index - INLINE_LEXICAL_FRAMES;
            if spilled < self.spill.len() {
                self.spill[spilled] = frame;
            } else {
                self.spill.push(frame);
            }
        }
    }
}

fn lexical_metrics_chars(chars: impl Iterator<Item = char>) -> (u64, u64, u64) {
    let mut tokens = 0_u64;
    let mut max_binary_chain = 0_u64;
    let mut inline = [LexicalFrame::UNOPENED; INLINE_LEXICAL_FRAMES];
    inline[0] = LexicalFrame::ROOT;
    let mut frames = FrameStack {
        inline: &mut inline,
        spill: Vec::new(),
    };
    // Depth of the next primary in the current frame (base plus prefixes),
    // the deepest node of the last completed operand (postfix `%` wraps
    // it), and the deepest node overall.
    let mut depth = 1_u64;
    let mut operand_peak = 1_u64;
    let mut max_depth = 1_u64;
    let mut frame = 0_usize;
    let mut chars = chars.peekable();

    // A completed primary sits at the current depth.
    macro_rules! complete_primary {
        () => {{
            operand_peak = depth;
            let current = frames.at(frame);
            current.peak = current.peak.max(depth);
            max_depth = max_depth.max(depth);
        }};
    }

    while let Some(ch) = chars.next() {
        if ch.is_whitespace() {
            continue;
        }
        tokens = tokens.saturating_add(1);
        match ch {
            '"' => {
                while let Some(current) = chars.next() {
                    if current == '"' {
                        if chars.peek().is_some_and(|next| *next == '"') {
                            chars.next();
                        } else {
                            break;
                        }
                    }
                }
                complete_primary!();
                frames.at(frame).expects_operand = false;
            }
            '\'' => {
                while let Some(current) = chars.next() {
                    if current == '\'' {
                        if chars.peek().is_some_and(|next| *next == '\'') {
                            chars.next();
                        } else {
                            break;
                        }
                    }
                }
                if chars.peek().is_some_and(|next| *next == '!') {
                    chars.next();
                }
                complete_primary!();
                frames.at(frame).expects_operand = false;
            }
            '(' => {
                let opener = depth;
                depth = depth.saturating_add(1);
                max_depth = max_depth.max(depth);
                if frame < MAX_LEXICAL_FRAME {
                    frame += 1;
                    frames.open(
                        frame,
                        LexicalFrame {
                            binary_chain: 0,
                            expects_operand: true,
                            operand_base: depth,
                            opener_depth: opener,
                            peak: depth,
                        },
                    );
                }
            }
            ')' => {
                let closed = *frames.at(frame);
                max_binary_chain = max_binary_chain.max(closed.binary_chain);
                // The closed group is the operand that a following `%` wraps.
                operand_peak = closed.peak;
                depth = closed.opener_depth;
                frame = frame.saturating_sub(1);
                let current = frames.at(frame);
                current.peak = current.peak.max(operand_peak);
                current.expects_operand = false;
            }
            '+' | '-' => {
                let current = frames.at(frame);
                if current.expects_operand {
                    depth = depth.saturating_add(1);
                    max_depth = max_depth.max(depth);
                } else {
                    current.binary_chain = current.binary_chain.saturating_add(1);
                    max_binary_chain = max_binary_chain.max(current.binary_chain);
                    current.expects_operand = true;
                    depth = current.operand_base;
                }
            }
            '{' => {
                // An array constant is one primary whatever it holds.
                tokens = tokens.saturating_add(array_constant_tokens(&mut chars));
                complete_primary!();
                frames.at(frame).expects_operand = false;
            }
            '[' => {
                // So is a structured reference.
                skip_brackets(&mut chars);
                complete_primary!();
                frames.at(frame).expects_operand = false;
            }
            '#' => {
                while chars.peek().is_some_and(|next| {
                    next.is_alphanumeric() || matches!(*next, '#' | '/' | '!' | '?')
                }) {
                    chars.next();
                }
                complete_primary!();
                frames.at(frame).expects_operand = false;
            }
            c if c.is_alphanumeric() || matches!(c, '_' | '$' | '.') => {
                while chars.peek().is_some_and(|next| {
                    next.is_alphanumeric()
                        || matches!(*next, '_' | '$' | '.' | '\'' | '!' | '?' | '#')
                }) {
                    chars.next();
                }
                complete_primary!();
                frames.at(frame).expects_operand = false;
            }
            '<' | '>' => {
                let current = frames.at(frame);
                current.binary_chain = current.binary_chain.saturating_add(1);
                max_binary_chain = max_binary_chain.max(current.binary_chain);
                if chars.peek().is_some_and(|next| matches!(*next, '=' | '>')) {
                    chars.next();
                }
                depth = current.operand_base;
                current.expects_operand = true;
            }
            '*' | '/' | '^' | '&' | '=' => {
                let current = frames.at(frame);
                current.binary_chain = current.binary_chain.saturating_add(1);
                max_binary_chain = max_binary_chain.max(current.binary_chain);
                depth = current.operand_base;
                current.expects_operand = true;
            }
            ',' => {
                let current = frames.at(frame);
                max_binary_chain = max_binary_chain.max(current.binary_chain);
                current.binary_chain = 0;
                current.expects_operand = true;
                depth = current.operand_base;
            }
            ':' => {
                // A range is one primary, so its end keeps the start's depth.
                frames.at(frame).expects_operand = true;
            }
            '%' => {
                let current = frames.at(frame);
                current.expects_operand = false;
                operand_peak = operand_peak.saturating_add(1);
                current.peak = current.peak.max(operand_peak);
                max_depth = max_depth.max(operand_peak);
            }
            _ => {}
        }
    }
    max_binary_chain = max_binary_chain.max(frames.at(frame).binary_chain);

    (tokens, max_depth, max_binary_chain)
}

/// Reads the rest of an array constant after its `{` and returns its tokens:
/// one for each value, sign, separator, and the closing `}`.
/// Inlined, so that the scan of other formulas keeps `chars` in registers.
#[inline(always)]
fn array_constant_tokens(chars: &mut std::iter::Peekable<impl Iterator<Item = char>>) -> u64 {
    let mut tokens = 0_u64;
    let mut in_word = false;
    while let Some(ch) = chars.next() {
        let continues_word = in_word;
        in_word = ch.is_alphanumeric() || matches!(ch, '_' | '$' | '.' | '#' | '/' | '!' | '?');
        if ch.is_whitespace() || (in_word && continues_word) {
            continue;
        }
        tokens = tokens.saturating_add(1);
        match ch {
            '"' => {
                while let Some(current) = chars.next() {
                    if current == '"' && chars.next_if_eq(&'"').is_none() {
                        break;
                    }
                }
            }
            '}' => break,
            _ => {}
        }
    }
    tokens
}

/// Reads the rest of a bracketed text after its `[`. An apostrophe escapes the
/// next character. Not inlined: few formulas hold brackets.
#[cold]
#[inline(never)]
fn skip_brackets(chars: &mut impl Iterator<Item = char>) {
    let mut depth = 1_u64;
    while let Some(ch) = chars.next() {
        match ch {
            '\'' => {
                chars.next();
            }
            '[' => depth += 1,
            ']' => {
                depth -= 1;
                if depth == 0 {
                    return;
                }
            }
            _ => {}
        }
    }
}

/// `nom::multi::many0` without the eager `Vec::with_capacity(4)`.
///
/// Function names and sheet prefixes run this once each and nearly always
/// match nothing, so deferring the allocation to the first match removes
/// most of its heap traffic. Matching, error, and infinite-loop behavior
/// are identical to nom's `many0`.
fn many0<I, O, E, F>(mut f: F) -> impl FnMut(I) -> IResult<I, Vec<O>, E>
where
    I: Clone + InputLength,
    F: Parser<I, O, E>,
    E: ParseError<I>,
{
    move |mut i: I| {
        let mut acc = Vec::new();
        loop {
            let len = i.input_len();
            match f.parse(i.clone()) {
                Err(nom::Err::Error(_)) => return Ok((i, acc)),
                Err(e) => return Err(e),
                Ok((i1, o)) => {
                    if i1.input_len() == len {
                        return Err(nom::Err::Error(E::from_error_kind(i, ErrorKind::Many0)));
                    }
                    i = i1;
                    acc.push(o);
                }
            }
        }
    }
}

/// Expression of binary operators over unary operands.
///
/// Precedence, lowest first: comparison (`=`, `<>`, `<`, `<=`, `>`, `>=`),
/// concatenation (`&`), `+`/`-`, `*`/`/`, and `^`; every level is left
/// associative. Each operator surrounded by optional ASCII whitespace is
/// followed by a unary operand: `+`/`-`/`@` prefixes, primaries (see
/// [`parse_primary`]) joined by reference operators, and postfix `%`. The
/// reference operators are, lowest first, the union `,`, which an argument of
/// a call cannot hold outside parentheses, the intersection, which is
/// whitespace between two operands, and the range `:` (see
/// [`parse_reference_op`]). A primary may be followed by arguments in
/// parentheses, which call its value, and by `#`. When an operand after an
/// operator does not parse, the expression ends before the operator and its
/// whitespace; when the first operand does not parse, the expression fails
/// with its error.
///
/// A parenthesized expression or a function argument is a nested
/// expression. Open nested expressions are kept on explicit stacks instead
/// of recursing, so the native stack this function uses does not grow with
/// nesting; on WebAssembly that stack is the engine's, which can be small.
/// The results, the error of a failing input included, are those of the
/// recursive descent that the grammar above describes.
fn parse_expr(input: &str) -> IResult<&str, Expr> {
    parse_expr_in(input, false)
}

/// [`parse_expr`], or an argument of a call if `is_argument`, which a comma
/// ends instead of joining references.
fn parse_expr_in(input: &str, is_argument: bool) -> IResult<&str, Expr> {
    // Operators with their left operands of every open expression; each
    // expression owns the entries from its `ExprState::base`.
    let mut pending: Vec<(Expr, Operator)> = Vec::new();
    // Arguments of every open call; each call owns those from its
    // `Call::first_arg`.
    let mut args: Vec<Expr> = Vec::new();
    // Open parentheses and calls, each with the expression it is an operand
    // of.
    let mut open: Vec<(ExprState<'_>, Construct<'_>)> = Vec::new();
    let mut expr = ExprState::new(input, 0, is_argument);
    let mut step = Step::Operand(input);
    loop {
        step = match step {
            Step::Operand(input) => {
                // A primary after a reference operator has no prefixes.
                let input = match expr.joins_reference {
                    true => input,
                    false => expr.read_prefixes(input),
                };
                match parse_primary(input) {
                    Primary::Parsed(result) => Step::Primary(result),
                    Primary::Paren { start, inner } => {
                        let inside = ExprState::new(inner, pending.len(), false);
                        let outer = std::mem::replace(&mut expr, inside);
                        open.push((outer, Construct::Paren { start }));
                        Step::Operand(inner)
                    }
                    Primary::Call { start, name, rest } => Step::Args(
                        rest,
                        Call {
                            start,
                            callee: Callee::Name(name),
                            first_arg: args.len(),
                        },
                    ),
                }
            }
            Step::Args(input, call) => {
                // An omitted argument before `)` or `,` is `Expr::Missing`.
                let input = input.trim_start();
                if let Some(rest) = input.strip_prefix(')') {
                    args.push(Expr::Missing);
                    Step::Primary(Ok((rest, call.finish(&mut args))))
                } else if let Some(rest) = input.strip_prefix(',') {
                    args.push(Expr::Missing);
                    Step::Args(rest, call)
                } else {
                    let argument = ExprState::new(input, pending.len(), true);
                    let outer = std::mem::replace(&mut expr, argument);
                    open.push((outer, Construct::Call(call)));
                    Step::Operand(input)
                }
            }
            Step::Primary(Ok((mut rest, mut primary))) => {
                if expr.joins_reference || may_go_on_as_reference(rest, expr.is_argument) {
                    match expr.read_reference(&mut pending, &mut args, rest, primary) {
                        Reference::Complete(end, operand) => (rest, primary) = (end, operand),
                        Reference::Open(next) => {
                            step = next;
                            continue;
                        }
                    }
                }
                let (rest, operand) = expr.finish_operand(rest, primary);
                match parse_binary_op(rest) {
                    Some((after_op, op)) => {
                        expr.push_operator(&mut pending, operand, Operator::Binary(op), rest);
                        Step::Operand(after_op)
                    }
                    None => Step::Done(rest, operand),
                }
            }
            Step::Primary(Err(nom::Err::Error(error))) => match expr.pop_operator(&mut pending) {
                None => Step::Failed(error),
                // An operator without an operand ends the expression before
                // the operator.
                Some(left) => Step::Done(expr.before_op, left),
            },
            Step::Primary(Err(error)) => return Err(error),
            Step::Done(end, last) => {
                let value = expr.reduce(&mut pending, last);
                let Some((outer, construct)) = open.pop() else {
                    return Ok((end, value));
                };
                expr = outer;
                match construct {
                    Construct::Paren { start } => match trim_multispace(end).strip_prefix(')') {
                        Some(rest) => Step::Primary(Ok((rest, Expr::Paren(Box::new(value))))),
                        None => {
                            value.release();
                            Step::Primary(parse_primary_after_nested(start))
                        }
                    },
                    Construct::Call(call) => {
                        args.push(value);
                        let input = end.trim_start();
                        if let Some(rest) = input.strip_prefix(',') {
                            Step::Args(rest, call)
                        } else if let Some(rest) = input.strip_prefix(')') {
                            Step::Primary(Ok((rest, call.finish(&mut args))))
                        } else {
                            Step::Primary(call.fail(&mut args))
                        }
                    }
                }
            }
            Step::Failed(error) => {
                let Some((outer, construct)) = open.pop() else {
                    return Err(nom::Err::Error(error));
                };
                // The failed expression holds no operators.
                expr = outer;
                Step::Primary(match construct {
                    Construct::Paren { start } => parse_primary_after_nested(start),
                    Construct::Call(call) => call.fail(&mut args),
                })
            }
        };
    }
}

/// What [`parse_expr`] does next.
enum Step<'a> {
    /// Parse an operand of the current expression at the input.
    Operand(&'a str),
    /// Continue the arguments of the call at the input after its `(` or a
    /// `,`.
    Args(&'a str, Call<'a>),
    /// The primary of the current operand parsed, or failed.
    Primary(IResult<&'a str, Expr>),
    /// The current expression ends at the input; the value is its last
    /// operand, not yet combined with the pending operators.
    Done(&'a str, Expr),
    /// The first operand of the current expression failed.
    Failed(nom::error::Error<&'a str>),
}

/// An open parenthesized expression or function call.
enum Construct<'a> {
    /// The input at the `(`, where the other primaries are tried when the
    /// parenthesized expression fails.
    Paren {
        start: &'a str,
    },
    Call(Call<'a>),
}

/// A call whose arguments are being parsed.
struct Call<'a> {
    /// The input at the name, where the other primaries are tried when the
    /// call fails, or at the arguments of a [`Callee::Value`].
    start: &'a str,
    callee: Callee<'a>,
    /// The index of the call's first argument in the argument stack.
    first_arg: usize,
}

/// What a [`Call`] calls.
enum Callee<'a> {
    /// The function of this name.
    Name(&'a str),
    /// The value of an expression.
    Value(Box<Expr>),
}

impl<'a> Call<'a> {
    /// Takes the call's arguments off `args` into its expression. Collecting
    /// the drained arguments allocates exactly their number, so the vector
    /// a calculation keeps has no spare capacity.
    fn finish(self, args: &mut Vec<Expr>) -> Expr {
        let args = args.drain(self.first_arg..).collect();
        match self.callee {
            Callee::Name(name) => Expr::Function {
                name: name.to_uppercase(),
                args,
            },
            Callee::Value(callee) => Expr::Call { callee, args },
        }
    }

    /// Takes the arguments of a call that failed off `args`, releases them,
    /// and tries the other primaries at the name. No alternative reads the
    /// arguments again, which would take twice the time for each level of
    /// nested calls: none accepts a `(` right behind a name, and behind a
    /// space, where a cell could go on as an intersection, none is tried.
    fn fail(self, args: &mut Vec<Expr>) -> IResult<&'a str, Expr> {
        for arg in args.drain(self.first_arg..) {
            arg.release();
        }
        match self.callee {
            Callee::Name(name)
                if !self.start[name.len()..].starts_with('(')
                    && parse_single_cell_ref(self.start).is_ok() =>
            {
                Err(reference_error(self.start))
            }
            Callee::Name(_) => parse_primary_after_nested(self.start),
            Callee::Value(callee) => {
                callee.release();
                Err(reference_error(self.start))
            }
        }
    }
}

/// An open expression, up to the operand being parsed.
struct ExprState<'a> {
    /// The index of the expression's first entry in the operator stack.
    /// Its entries have strictly increasing precedence from bottom to top.
    /// Applying the operators below an operator that bind at least as
    /// tightly before pushing it gives the same tree as applying them at the
    /// end.
    base: usize,
    /// The input before the expression's top operator.
    before_op: &'a str,
    /// The unary prefixes of the operand being parsed: whitespace, `-`, `+`,
    /// and `@`.
    prefixes: &'a str,
    /// Whether the expression is an argument of a call, which a comma ends.
    is_argument: bool,
    /// Whether the expression's top operator is a reference operator, so that
    /// the primary being parsed is its right operand.
    joins_reference: bool,
}

impl<'a> ExprState<'a> {
    fn new(input: &'a str, base: usize, is_argument: bool) -> Self {
        Self {
            base,
            before_op: input,
            prefixes: "",
            is_argument,
            joins_reference: false,
        }
    }

    /// Reads the unary prefixes of an operand, each preceded by optional
    /// whitespace, and returns the input after them.
    fn read_prefixes(&mut self, input: &'a str) -> &'a str {
        let start = input;
        let mut input = input.trim_start();
        while let Some(rest) = input.strip_prefix(['-', '+', '@']) {
            input = rest.trim_start();
        }
        self.prefixes = &start[..start.len() - input.len()];
        input
    }

    /// Applies postfix `%` operators, each with optional ASCII whitespace
    /// on both sides, and then the prefixes innermost last, so `-+1%` is
    /// `Neg(Pos(Percent(1)))`. An `@`, which becomes a call of [`SINGLE`],
    /// binds tighter than `%` next to the primary.
    fn finish_operand<'i>(&self, input: &'i str, primary: Expr) -> (&'i str, Expr) {
        let mut input = input;
        let (prefixes, mut result) = apply_single(self.prefixes, primary);
        while let Some(rest) = trim_multispace(input).strip_prefix('%') {
            input = trim_multispace(rest);
            result = Expr::UnaryOp {
                op: UnaryOperator::Percent,
                operand: Box::new(result),
            };
        }
        for prefix in prefixes.chars().rev() {
            let op = match prefix {
                '-' => UnaryOperator::Neg,
                '+' => UnaryOperator::Pos,
                '@' => {
                    result = stored_call(SINGLE, result);
                    continue;
                }
                _ => continue,
            };
            result = Expr::UnaryOp {
                op,
                operand: Box::new(result),
            };
        }
        (input, result)
    }

    /// Continues the operand after `primary`, which a reference operator may
    /// precede or follow, or arguments or a `#` follow.
    #[inline(never)]
    fn read_reference(
        &mut self,
        pending: &mut Vec<(Expr, Operator)>,
        args: &mut Vec<Expr>,
        input: &'a str,
        primary: Expr,
    ) -> Reference<'a> {
        if let Some(rest) = opened_arguments(input, &primary) {
            let call = Call {
                start: rest,
                callee: Callee::Value(Box::new(primary)),
                first_arg: args.len(),
            };
            return Reference::Open(match rest.strip_prefix(')') {
                Some(rest) => Step::Primary(Ok((rest, call.finish(args)))),
                None => Step::Args(rest, call),
            });
        }
        if !may_be_reference(&primary) {
            if self.joins_reference {
                primary.release();
                return Reference::Open(Step::Primary(Err(reference_error(input))));
            }
            return Reference::Complete(input, primary);
        }
        let (rest, primary) = match input.strip_prefix('#') {
            Some(rest) => (rest, stored_call(ANCHORARRAY, primary)),
            None => (input, primary),
        };
        if let Some((after_op, op)) = parse_reference_op(rest, self.is_argument) {
            let mut primary = primary;
            // Excel reads (@A1:B2,C3) as ((@A1:B2),C3).
            if op == ReferenceOperator::Union && self.prefixes.contains('@') {
                while pending.len() > self.base
                    && matches!(pending.last(), Some((_, Operator::Reference(_))))
                {
                    primary = reduce_top(pending, primary);
                }
                (self.prefixes, primary) = apply_single(self.prefixes, primary);
            }
            self.push_operator(pending, primary, Operator::Reference(op), rest);
            self.joins_reference = true;
            return Reference::Open(Step::Operand(after_op));
        }
        let mut operand = primary;
        while pending.len() > self.base
            && matches!(pending.last(), Some((_, Operator::Reference(_))))
        {
            operand = reduce_top(pending, operand);
        }
        self.joins_reference = false;
        Reference::Complete(rest, operand)
    }

    /// Pushes `op`, found at `before_op` after `operand`, first applying
    /// the expression's operators that bind at least as tightly.
    #[inline(always)]
    fn push_operator(
        &mut self,
        pending: &mut Vec<(Expr, Operator)>,
        operand: Expr,
        op: Operator,
        before_op: &'a str,
    ) {
        let level = precedence(op);
        let mut left = operand;
        while pending.len() > self.base
            && pending
                .last()
                .is_some_and(|(_, waiting)| precedence(*waiting) >= level)
        {
            left = reduce_top(pending, left);
        }
        pending.push((left, op));
        self.before_op = before_op;
    }

    /// Pops the expression's top operator and returns its left operand, or
    /// `None` when the expression has no operator.
    fn pop_operator(&self, pending: &mut Vec<(Expr, Operator)>) -> Option<Expr> {
        if pending.len() > self.base {
            pending.pop().map(|(left, _)| left)
        } else {
            None
        }
    }

    /// Applies every operator of the expression, with `last` as the right
    /// operand of the top one.
    fn reduce(&self, pending: &mut Vec<(Expr, Operator)>, last: Expr) -> Expr {
        let mut value = last;
        while pending.len() > self.base {
            value = reduce_top(pending, value);
        }
        value
    }
}

/// Applies the `@` at the end of `prefixes` to `operand`, and returns the prefixes
/// before them.
#[inline]
fn apply_single(mut prefixes: &str, mut operand: Expr) -> (&str, Expr) {
    if !prefixes.is_empty() {
        while let Some(rest) = prefixes.trim_end().strip_suffix('@') {
            prefixes = rest;
            operand = stored_call(SINGLE, operand);
        }
    }
    (prefixes, operand)
}

/// What [`ExprState::read_reference`] found.
enum Reference<'a> {
    /// The primaries of the operand, joined, and the input after them.
    Complete(&'a str, Expr),
    /// The operand goes on with this step.
    Open(Step<'a>),
}

/// An operator between two operands.
#[derive(Clone, Copy)]
enum Operator {
    Binary(BinaryOperator),
    Reference(ReferenceOperator),
}

/// Pops the top operator and applies it to its left operand and `right`.
#[inline(always)]
fn reduce_top(pending: &mut Vec<(Expr, Operator)>, right: Expr) -> Expr {
    match pending.pop() {
        Some((left, Operator::Binary(op))) => Expr::BinaryOp {
            op,
            left: Box::new(left),
            right: Box::new(right),
        },
        Some((left, Operator::Reference(op))) => join_references(op, left, right),
        None => right,
    }
}

/// The reference operator `op` between `left` and `right`. Two cells around a
/// colon with spaces are the range that they are without: in `Data!A1 : B2`
/// both are on the sheet Data.
#[cold]
#[inline(never)]
fn join_references(op: ReferenceOperator, left: Expr, right: Expr) -> Expr {
    match (op, left, right) {
        (ReferenceOperator::Range, Expr::CellRef(start), Expr::CellRef(end)) => {
            Expr::Range { start, end }
        }
        (op, left, right) => Expr::ReferenceOp {
            op,
            left: Box::new(left),
            right: Box::new(right),
        },
    }
}

/// Binding strength of `op`; a higher level binds tighter.
#[inline]
fn precedence(op: Operator) -> u8 {
    let op = match op {
        Operator::Binary(op) => op,
        Operator::Reference(ReferenceOperator::Union) => return 5,
        Operator::Reference(ReferenceOperator::Intersection) => return 6,
        Operator::Reference(ReferenceOperator::Range) => return 7,
    };
    match op {
        BinaryOperator::Eq
        | BinaryOperator::Ne
        | BinaryOperator::Lt
        | BinaryOperator::Le
        | BinaryOperator::Gt
        | BinaryOperator::Ge => 0,
        BinaryOperator::Concat => 1,
        BinaryOperator::Add | BinaryOperator::Sub => 2,
        BinaryOperator::Mul | BinaryOperator::Div => 3,
        BinaryOperator::Pow => 4,
    }
}

/// Parses a binary operator with optional ASCII whitespace on both sides
/// and returns the input after it, or `None` when `input` does not start
/// with one. `<=`, `>=`, and `<>` win over `<` and `>`.
#[inline]
fn parse_binary_op(input: &str) -> Option<(&str, BinaryOperator)> {
    let input = trim_multispace(input);
    let bytes = input.as_bytes();
    let (op, len) = match bytes.first()? {
        b'^' => (BinaryOperator::Pow, 1),
        b'*' => (BinaryOperator::Mul, 1),
        b'/' => (BinaryOperator::Div, 1),
        b'+' => (BinaryOperator::Add, 1),
        b'-' => (BinaryOperator::Sub, 1),
        b'&' => (BinaryOperator::Concat, 1),
        b'=' => (BinaryOperator::Eq, 1),
        b'<' => match bytes.get(1) {
            Some(b'=') => (BinaryOperator::Le, 2),
            Some(b'>') => (BinaryOperator::Ne, 2),
            _ => (BinaryOperator::Lt, 1),
        },
        b'>' => match bytes.get(1) {
            Some(b'=') => (BinaryOperator::Ge, 2),
            _ => (BinaryOperator::Gt, 1),
        },
        _ => return None,
    };
    Some((trim_multispace(&input[len..]), op))
}

/// Whether the operand that a primary before `input` starts may go on with a
/// reference operator, arguments, or `#`. False for the plain operands of most
/// formulas, which end the formula or an argument or precede another operator.
#[inline]
fn may_go_on_as_reference(input: &str, in_argument: bool) -> bool {
    match trim_multispace(input).as_bytes().first() {
        None => false,
        Some(b',') => !in_argument,
        Some(b')' | b'+' | b'-' | b'*' | b'/' | b'^' | b'&' | b'=' | b'<' | b'>' | b'%') => false,
        Some(_) => true,
    }
}

/// Parses the reference operator after an operand and returns the input after
/// it: `:` or, unless `in_argument`, `,`, each with optional ASCII whitespace
/// on both sides, or the whitespace before another operand, which is the
/// intersection.
fn parse_reference_op(input: &str, in_argument: bool) -> Option<(&str, ReferenceOperator)> {
    if !may_go_on_as_reference(input, in_argument) {
        return None;
    }
    let after_space = trim_multispace(input);
    if let Some(rest) = after_space.strip_prefix(':') {
        return Some((trim_multispace(rest), ReferenceOperator::Range));
    }
    if let Some(rest) = after_space.strip_prefix(',') {
        return Some((trim_multispace(rest), ReferenceOperator::Union));
    }
    (after_space.len() < input.len()).then_some((after_space, ReferenceOperator::Intersection))
}

/// Whether `expr`, inside any parentheses, can give a reference, so that a
/// reference operator may join it.
fn may_be_reference(expr: &Expr) -> bool {
    let mut expr = expr;
    while let Expr::Paren(inner) = expr {
        expr = inner;
    }
    matches!(
        expr,
        Expr::CellRef(_)
            | Expr::Range { .. }
            | Expr::Name(_)
            | Expr::Error(_)
            | Expr::Function { .. }
            | Expr::Call { .. }
            | Expr::ReferenceOp { .. }
            | Expr::TableRef(_)
            | Expr::SheetSpan(_)
    )
}

/// Whether `after_name`, the input behind the word `name`, starts the
/// arguments of a call. Behind a space they do so for a function that SheetKit
/// knows; for any other word the space is an intersection, as in `B2 (A1:C3)`.
fn starts_arguments(name: &str, after_name: &str) -> bool {
    after_name.starts_with('(')
        || (trim_multispace(after_name).starts_with('(')
            && functions::resolve_function(&name.to_uppercase()).is_some())
}

/// The input after the `(` and any ASCII whitespace when arguments follow
/// `primary` and call its value: a function, a call, a parenthesized
/// expression, or a name or cell on a sheet, as in `Sheet1!Name(2)`. Without
/// a sheet those are the function names that [`parse_primary`] reads.
fn opened_arguments<'a>(input: &'a str, primary: &Expr) -> Option<&'a str> {
    let rest = input.strip_prefix('(')?;
    let is_callable = match primary {
        Expr::Function { .. } | Expr::Call { .. } | Expr::Paren(_) | Expr::Name(_) => true,
        Expr::CellRef(cell) => cell.sheet.is_some(),
        _ => false,
    };
    is_callable.then(|| trim_multispace(rest))
}

/// The function that files hold for the operator `@`.
const SINGLE: &str = "_XLFN.SINGLE";
/// The function that files hold for the operator `#`, which stands for the
/// cells that the formula of a cell fills.
const ANCHORARRAY: &str = "_XLFN.ANCHORARRAY";

/// A call of the function `name` with the argument `arg`.
fn stored_call(name: &str, arg: Expr) -> Expr {
    Expr::Function {
        name: name.to_string(),
        args: vec![arg],
    }
}

/// `input` without the leading spaces, tabs, carriage returns, and line
/// feeds that `multispace0` consumes.
#[inline]
fn trim_multispace(input: &str) -> &str {
    match input.as_bytes().first() {
        Some(b' ' | b'\t' | b'\r' | b'\n') => input.trim_start_matches([' ', '\t', '\r', '\n']),
        _ => input,
    }
}

/// How [`parse_primary`] continues: with a parsed primary or its error, or
/// with a parenthesized expression or function call whose nested
/// expressions [`parse_expr`] parses next.
enum Primary<'a> {
    Parsed(IResult<&'a str, Expr>),
    /// The input at the `(` and after it and any ASCII whitespace.
    Paren {
        start: &'a str,
        inner: &'a str,
    },
    /// The input at the name, the name, and the input after the `(` and any
    /// ASCII whitespace.
    Call {
        start: &'a str,
        name: &'a str,
        rest: &'a str,
    },
}

/// Primary expressions: literals, references, function calls, parenthesized expressions.
///
/// The alternatives run in order like `alt`, except that one whose first
/// character cannot start a match is skipped. A skipped alternative could
/// only have failed with a recoverable error, and `alt` reports the error of
/// its last alternative, which always runs, so every result is unchanged.
/// A parenthesized expression, and a function call with arguments, is
/// returned for [`parse_expr`] to parse; when it fails, the alternatives
/// after it run in [`parse_primary_after_nested`].
fn parse_primary(input: &str) -> Primary<'_> {
    let input = input.trim_start();
    #[cfg(test)]
    if tests::all_primary_alternatives() {
        return Primary::Parsed(alt((
            parse_array_constant,
            parse_brackets,
            parse_paren_expr,
            parse_string_literal,
            parse_error_literal,
            parse_function_call,
            parse_bool_literal,
            parse_cell_ref_or_range,
            parse_line_range,
            parse_name,
            parse_number_literal,
        ))(input));
    }

    macro_rules! attempt {
        ($parser:expr) => {
            match $parser(input) {
                Err(nom::Err::Error(_)) => {}
                result => return Primary::Parsed(result),
            }
        };
    }

    let Some(first) = input.chars().next() else {
        return Primary::Parsed(parse_number_literal(input));
    };
    match first {
        // The `char('(')` and `multispace0` of a parenthesized expression.
        '(' => {
            return Primary::Paren {
                start: input,
                inner: trim_multispace(&input[1..]),
            }
        }
        '"' => attempt!(parse_string_literal),
        '#' => attempt!(parse_error_literal),
        '{' => attempt!(parse_array_constant),
        '[' => attempt!(parse_brackets),
        _ => {}
    }
    if first.is_alphabetic() || first == '_' {
        match parse_function_head(input) {
            Ok((rest, name)) => {
                if let Some(rest) = rest.strip_prefix(')') {
                    return Primary::Parsed(Ok((
                        rest,
                        Expr::Function {
                            name: name.to_uppercase(),
                            args: vec![],
                        },
                    )));
                }
                return Primary::Call {
                    start: input,
                    name,
                    rest,
                };
            }
            Err(nom::Err::Error(_)) => {}
            Err(error) => return Primary::Parsed(Err(error)),
        }
    }
    Primary::Parsed(parse_primary_after_nested(input))
}

/// The alternatives of [`parse_primary`] after the parenthesized expression
/// and the function call, at the trimmed `input` where one of those failed or
/// none applies.
fn parse_primary_after_nested(input: &str) -> IResult<&str, Expr> {
    macro_rules! attempt {
        ($parser:expr) => {
            match $parser(input) {
                Err(nom::Err::Error(_)) => {}
                result => return result,
            }
        };
    }

    let Some(first) = input.chars().next() else {
        return parse_number_literal(input);
    };
    // `tag_no_case` lowercases by Unicode rules, so only ASCII is ruled out.
    if !first.is_ascii() || matches!(first, 't' | 'T' | 'f' | 'F') {
        attempt!(parse_bool_literal);
    }
    if matches!(first, '\'' | '$') {
        attempt!(parse_cell_ref_or_range);
        attempt!(parse_line_range);
        attempt!(parse_name);
    } else if first == '\\' {
        attempt!(parse_name);
    } else if is_unquoted_sheet_name_char(first) {
        // An unquoted sheet name, a whole-row reference and every reference
        // that starts with a digit or `_` continue this word with `!` or `:`.
        let after_word = input.trim_start_matches(is_unquoted_sheet_name_char);
        let sheet_or_range = after_word.starts_with([':', '!']);
        if first.is_ascii_alphabetic() || after_word.starts_with('!') {
            attempt!(parse_cell_ref_or_range);
        }
        if sheet_or_range {
            attempt!(parse_line_range);
        }
        if first.is_alphabetic() || first == '_' || after_word.starts_with('!') {
            attempt!(parse_name);
        }
    }
    parse_number_literal(input)
}

/// Parse a numeric literal (integer, decimal, or scientific notation).
/// The integer part may be left out, as in `.5`. Digits after the 15th
/// significant one count as 0.
fn parse_number_literal(input: &str) -> IResult<&str, Expr> {
    let digits = |input| take_while1::<_, &str, _>(|c: char| c.is_ascii_digit())(input);
    let (input, num_str) = recognize(pair(
        alt((
            recognize(pair(tag("."), digits)),
            recognize(pair(digits, opt(pair(tag("."), digits)))),
        )),
        opt(tuple((one_of("eE"), opt(one_of("+-")), digits))),
    ))(input)?;
    let n: f64 = cut_to_15_digits(num_str).parse().map_err(|_| {
        nom::Err::Error(nom::error::Error::new(input, nom::error::ErrorKind::Float))
    })?;
    Ok((input, Expr::Number(n)))
}

/// `literal` with every digit after the 15th significant one of its mantissa
/// replaced by 0, which is how Excel reads the numbers of a formula.
fn cut_to_15_digits(literal: &str) -> Cow<'_, str> {
    if literal.len() <= 15 {
        return Cow::Borrowed(literal);
    }
    let mantissa = literal.find(['e', 'E']).unwrap_or(literal.len());
    let mut digits = 0;
    for (at, byte) in literal[..mantissa].bytes().enumerate() {
        if byte == b'.' || (digits == 0 && byte == b'0') {
            continue;
        }
        digits += 1;
        if digits > 15 {
            let zeros = literal[at..mantissa]
                .chars()
                .map(|c| if c == '.' { c } else { '0' });
            let mut cut = literal[..at].to_string();
            cut.extend(zeros);
            cut.push_str(&literal[mantissa..]);
            return Cow::Owned(cut);
        }
    }
    Cow::Borrowed(literal)
}

/// Smallest decimal exponent of a number in a formula that Excel opens.
const MIN_LITERAL_EXPONENT: i64 = -309;
/// Largest decimal exponent of a number in a formula that Excel opens.
const MAX_LITERAL_EXPONENT: i64 = 307;

/// Rejects formula text for a cell that holds a number whose decimal exponent
/// Excel does not read, such as `1E308`: Excel reports a file with such a
/// formula as damaged.
///
/// Scans the text instead of parsing it, because cells also store formulas
/// that this crate does not calculate. Quoted text, names, references, and the
/// text in brackets are passed over.
///
/// # Errors
///
/// Returns [`Error::InvalidArgument`] naming the first such number.
pub(crate) fn check_literal_exponents(formula: &str) -> Result<()> {
    let bytes = formula.as_bytes();
    if !may_exceed_exponents(bytes) {
        return Ok(());
    }
    let is_word = |byte: &u8| {
        byte.is_ascii_alphanumeric()
            || matches!(byte, b'_' | b'.' | b'$' | b'?' | b'\\')
            || !byte.is_ascii()
    };
    let mut at = 0;
    while let Some(byte) = bytes.get(at) {
        let rest = &bytes[at..];
        at += match byte {
            b'"' | b'\'' => {
                let closing = rest[1..].iter().position(|next| next == byte);
                closing.map_or(rest.len(), |closing| closing + 2)
            }
            b'[' => bracketed_len(rest),
            _ if is_word(byte) => {
                let literal = literal_len(rest);
                let word = rest.iter().take_while(|byte| is_word(byte)).count();
                // A longer word is a name, and one before `!` a sheet.
                if word <= literal && rest.get(literal) != Some(&b'!') {
                    check_literal_exponent(&formula[at..at + literal])?;
                }
                word.max(literal)
            }
            _ => 1,
        };
    }
    Ok(())
}

/// Whether a formula could hold a number outside the exponents that Excel
/// reads: only a long one, or one with an exponent of three digits, can.
#[inline]
fn may_exceed_exponents(formula: &[u8]) -> bool {
    /// A number with an exponent of two digits needs more characters.
    const MIN_LONG_LITERAL: usize = 200;
    // Without an early exit the search compiles to vector instructions, and
    // every formula that is written passes it.
    let has_exponent = formula
        .iter()
        .fold(false, |found, byte| found | (byte | 0x20 == b'e'));
    formula.len() >= MIN_LONG_LITERAL || (has_exponent && has_long_exponent(formula))
}

/// Whether an E after a digit or decimal point starts an exponent of at least
/// three digits.
fn has_long_exponent(formula: &[u8]) -> bool {
    formula.windows(2).enumerate().any(|(at, pair)| {
        if !matches!(pair, [b'0'..=b'9' | b'.', b'e' | b'E']) {
            return false;
        }
        let exponent = &formula[at + 2..];
        let digits = exponent.strip_prefix(b"-").unwrap_or(exponent);
        let digits = digits.strip_prefix(b"+").unwrap_or(digits);
        digits.len() >= 3 && digits[..3].iter().all(u8::is_ascii_digit)
    })
}

/// Length of the bracketed text that `text` starts with, in which `'` escapes
/// the next character, or all of it when no bracket closes it.
fn bracketed_len(text: &[u8]) -> usize {
    let mut depth = 0usize;
    let mut bytes = text.iter().enumerate();
    while let Some((at, byte)) = bytes.next() {
        match byte {
            b'\'' => {
                bytes.next();
            }
            b'[' => depth += 1,
            b']' => {
                depth -= 1;
                if depth == 0 {
                    return at + 1;
                }
            }
            _ => {}
        }
    }
    text.len()
}

/// Length of the number, with its exponent, that `text` starts with, or 0.
fn literal_len(text: &[u8]) -> usize {
    let digits = |from: usize| {
        text[from..]
            .iter()
            .take_while(|byte| byte.is_ascii_digit())
            .count()
    };
    let whole = digits(0);
    let mut end = whole;
    if text.get(end) == Some(&b'.') {
        end += 1 + digits(end + 1);
    }
    if end == whole + 1 && whole == 0 {
        return 0;
    }
    if end > 0 && matches!(text.get(end), Some(b'e' | b'E')) {
        let sign = usize::from(matches!(text.get(end + 1), Some(b'+' | b'-')));
        let exponent = digits((end + 1 + sign).min(text.len()));
        if exponent > 0 {
            end += 1 + sign + exponent;
        }
    }
    end
}

/// Rejects the number `literal` when its first significant digit has a decimal
/// exponent that Excel does not read. For 0 that is one below the exponent as
/// written.
fn check_literal_exponent(literal: &str) -> Result<()> {
    let (mantissa, exponent) = literal.split_once(['e', 'E']).unwrap_or((literal, "0"));
    let (negative, digits) = match exponent.as_bytes().first() {
        Some(b'-') => (true, &exponent[1..]),
        Some(b'+') => (false, &exponent[1..]),
        _ => (false, exponent),
    };
    let size = digits.bytes().fold(0i64, |size, digit| {
        size.saturating_mul(10)
            .saturating_add(i64::from(digit - b'0'))
    });
    let written = if negative { -size } else { size };
    let whole = mantissa.find('.').unwrap_or(mantissa.len());
    let first = mantissa.find(|c| matches!(c, '1'..='9'));
    let shift = first.map_or(-1, |at| {
        // The digits before the point count up from it, those after it down.
        let (at, whole) = (at as i64, whole as i64);
        if at < whole {
            whole - at - 1
        } else {
            whole - at
        }
    });
    if (MIN_LITERAL_EXPONENT..=MAX_LITERAL_EXPONENT).contains(&written.saturating_add(shift)) {
        return Ok(());
    }
    Err(Error::InvalidArgument(format!(
        "Excel cannot open a formula with the number {}: its decimal exponent must be from \
         {MIN_LITERAL_EXPONENT} to {MAX_LITERAL_EXPONENT}",
        Echo(literal)
    )))
}

/// Parse an array constant such as `{1,-2;"a",TRUE}`: rows, separated by `;`, of
/// equally many values, separated by `,`, with optional ASCII whitespace around
/// each value. A value is a number with at most one sign, text, a logical
/// value, or an error value; it cannot be an expression or another array.
fn parse_array_constant(input: &str) -> IResult<&str, Expr> {
    let error = || nom::Err::Error(nom::error::Error::new(input, ErrorKind::Verify));
    let mut rest = input.strip_prefix('{').ok_or_else(error)?;
    let mut values = Vec::new();
    let mut rows = 0;
    // The length of every row, once the first one is complete.
    let mut columns = 0;
    loop {
        let (after, value) = parse_array_value(trim_multispace(rest))?;
        values.push(value);
        let after = trim_multispace(after);
        if let Some(next) = after.strip_prefix(',') {
            rest = next;
            continue;
        }
        rows += 1;
        if rows == 1 {
            columns = values.len();
        } else if values.len() != rows * columns {
            return Err(error());
        }
        if let Some(next) = after.strip_prefix(';') {
            rest = next;
            continue;
        }
        let after = after.strip_prefix('}').ok_or_else(error)?;
        let array = ArrayConstant::new(columns, values).ok_or_else(error)?;
        return Ok((after, Expr::Array(array)));
    }
}

/// Parse one value of an array constant.
fn parse_array_value(input: &str) -> IResult<&str, CellValue> {
    /// Excel reads these in any letter case.
    const ERRORS: [&str; 7] = [
        "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#NULL!", "#N/A",
    ];
    if input.starts_with('#') {
        let code = ERRORS.into_iter().find(|code| {
            let found = input.get(..code.len());
            found.is_some_and(|found| found.eq_ignore_ascii_case(code))
        });
        let code = code.ok_or_else(|| reference_error(input))?;
        return Ok((&input[code.len()..], CellValue::Error(code.to_string())));
    }
    let (unsigned, sign) = match input.as_bytes().first() {
        Some(b'-') => (&input[1..], -1.0),
        Some(b'+') => (&input[1..], 1.0),
        _ => (input, 1.0),
    };
    let (rest, value) = match unsigned.as_bytes().first() {
        Some(b'0'..=b'9' | b'.') => parse_number_literal(unsigned)?,
        _ => alt((parse_string_literal, parse_bool_literal))(input)?,
    };
    let value = match value {
        Expr::Number(number) => CellValue::Number(sign * number),
        Expr::String(text) => CellValue::String(text),
        Expr::Bool(value) => CellValue::Bool(value),
        _ => return Err(reference_error(input)),
    };
    Ok((rest, value))
}

/// Parse a string literal with `"` delimiters. `""` is an escaped quote (Excel convention).
fn parse_string_literal(input: &str) -> IResult<&str, Expr> {
    let (input, _) = tag("\"")(input)?;
    let mut result = String::new();
    let mut remaining = input;
    loop {
        if remaining.is_empty() {
            return Err(nom::Err::Error(nom::error::Error::new(
                remaining,
                nom::error::ErrorKind::Tag,
            )));
        }
        if remaining.starts_with("\"\"") {
            result.push('"');
            remaining = &remaining[2..];
        } else if remaining.starts_with('"') {
            remaining = &remaining[1..];
            break;
        } else {
            let c = remaining.chars().next().unwrap();
            result.push(c);
            remaining = &remaining[c.len_utf8()..];
        }
    }
    Ok((remaining, Expr::String(result)))
}

/// Parse a boolean literal: TRUE or FALSE (case-insensitive).
fn parse_bool_literal(input: &str) -> IResult<&str, Expr> {
    let (input, val) = alt((
        value(
            true,
            terminated(tag_no_case("TRUE"), not_alnum_or_underscore),
        ),
        value(
            false,
            terminated(tag_no_case("FALSE"), not_alnum_or_underscore),
        ),
    ))(input)?;
    Ok((input, Expr::Bool(val)))
}

/// Succeeds if the next character is NOT alphanumeric or underscore, or if at end of input.
/// This prevents "TRUE1" from being parsed as Bool(true) with leftover "1".
fn not_alnum_or_underscore(input: &str) -> IResult<&str, ()> {
    if input.is_empty() {
        return Ok((input, ()));
    }
    let c = input.chars().next().unwrap();
    if c.is_alphanumeric() || c == '_' {
        Err(nom::Err::Error(nom::error::Error::new(
            input,
            nom::error::ErrorKind::Alpha,
        )))
    } else {
        Ok((input, ()))
    }
}

/// Parse an Excel error literal (#DIV/0!, #VALUE!, etc.). The cells, rows,
/// columns, or name behind a `#REF!` that stands for a deleted sheet are part
/// of it.
fn parse_error_literal(input: &str) -> IResult<&str, Expr> {
    let (input, err) = alt((
        tag("#DIV/0!"),
        tag("#VALUE!"),
        tag("#REF!"),
        tag("#NAME?"),
        tag("#NUM!"),
        tag("#NULL!"),
        tag("#N/A"),
    ))(input)?;
    let rest = match err {
        "#REF!" => after_deleted_sheet(input),
        _ => input,
    };
    Ok((rest, Expr::Error(err.to_string())))
}

/// The input behind the cells, rows, columns, or name with which `input`, the
/// text after `#REF!`, goes on, or `input` when none of them follows.
fn after_deleted_sheet(mut input: &str) -> &str {
    while input.starts_with(|c: char| c.is_alphabetic() || matches!(c, '_' | '$')) {
        // `Sheet1!#REF!` goes on in the same way. [`parse_name`] reads it by
        // calling this function, which text that repeats it would nest thousands
        // of times.
        let after_word = input.trim_start_matches(is_unquoted_sheet_name_char);
        if let Some(rest) = after_word.strip_prefix("!#REF!") {
            input = rest;
            continue;
        }
        let reference = alt((parse_cell_ref_or_range, parse_line_range, parse_name))(input);
        return reference.map_or(input, |(rest, _)| rest);
    }
    input
}

/// Parse a cell reference (possibly with a sheet prefix) or a range (A1:B10).
fn parse_cell_ref_or_range(input: &str) -> IResult<&str, Expr> {
    let (input, first) = parse_single_cell_ref(input)?;
    // A colon before anything but a cell is a range operator.
    if let Some(Ok((input, second))) = input.strip_prefix(':').map(parse_single_cell_ref) {
        // Excel reads P!A1:C1# as (P!A1:C1)#, but P!A1:P!C1# as P!A1:(P!C1#).
        if second.sheet.is_none() || !input.starts_with('#') {
            return Ok((input, range_on_sheets(first, second)));
        }
    }
    if names_several_sheets(&first) {
        let last = CellReference {
            sheet: None,
            ..first.clone()
        };
        return Ok((input, range_on_sheets(first, last)));
    }
    Ok((input, Expr::CellRef(first)))
}

/// Whether `input` may start with the name of a sheet, told by the character
/// behind its first letters and digits. Most references have none.
#[inline]
fn may_have_sheet_prefix(input: &str) -> bool {
    let end = input.bytes().find(|byte| !byte.is_ascii_alphanumeric());
    !matches!(
        end,
        None | Some(b'$' | b':' | b',' | b')' | b' ' | b'+' | b'-' | b'*' | b'/' | b'^')
            | Some(b'&' | b'=' | b'<' | b'>' | b'%' | b';' | b'}')
    )
}

/// Parse a single cell reference, optionally prefixed with a sheet name.
/// A token that names no cell of the grid, such as `Rate1`, `A0` or
/// `A1048577`, or that goes on as a name, such as `Q1_total`, is not a
/// reference.
fn parse_single_cell_ref(input: &str) -> IResult<&str, CellReference> {
    let (input, sheet) = match may_have_sheet_prefix(input) {
        true => opt(parse_sheet_prefix)(input)?,
        false => (input, None),
    };
    let (input, (abs_col, col)) = parse_column_part(input)?;
    let (input, (abs_row, row)) = parse_row_part(input)?;
    if input.starts_with(is_unquoted_sheet_name_char) {
        return Err(reference_error(input));
    }
    Ok((
        input,
        CellReference {
            col,
            row,
            abs_col,
            abs_row,
            sheet,
        },
    ))
}

/// Whether the sheet name of `cell` was written as `'Jan:Mar'`, which names the
/// sheets from one to another. A name in brackets is that of a workbook, whose
/// sheets have no tree.
#[inline]
fn names_several_sheets(cell: &CellReference) -> bool {
    let sheet = cell.sheet.as_deref();
    sheet.is_some_and(|name| name.contains(':') && !name.contains('['))
}

/// The range from `start` to `end` on the sheets that `start` names.
fn range_on_sheets(mut start: CellReference, end: CellReference) -> Expr {
    if end.sheet.is_none() && names_several_sheets(&start) {
        let sheets = start.sheet.take().unwrap_or_default();
        if let Some((first, last)) = sheets.split_once(':') {
            return Expr::SheetSpan(Box::new(SheetSpan::new(
                first.to_string(),
                last.to_string(),
                start,
                end,
            )));
        }
    }
    Expr::Range { start, end }
}

/// Parse a reference to several sheets whose names need no quotes, such as
/// `Jan:Mar!A1:B2`.
fn parse_sheet_span(input: &str) -> IResult<&str, Expr> {
    let (last, first) = take_while1(is_unquoted_sheet_name_char)(input)?;
    let (cells, last) = parse_unquoted_sheet_prefix(last.strip_prefix(':').unwrap_or(last))?;
    let (rest, reference) = alt((parse_cell_ref_or_range, parse_line_range))(cells)?;
    let (start, end) = match reference {
        Expr::CellRef(cell) => (cell.clone(), cell),
        Expr::Range { start, end } => (start, end),
        _ => return Err(reference_error(cells)),
    };
    if start.sheet.is_some() || end.sheet.is_some() {
        return Err(reference_error(cells));
    }
    let span = SheetSpan::new(first.to_string(), last, start, end);
    Ok((rest, Expr::SheetSpan(Box::new(span))))
}

/// Whether `text` is written like a defined name.
pub(super) fn is_name(text: &str) -> bool {
    text.starts_with(|c: char| c.is_alphabetic() || matches!(c, '_' | '\\'))
        && text.chars().all(is_name_char)
}

/// Whether `ch` may appear in a defined name behind its first character.
fn is_name_char(ch: char) -> bool {
    is_unquoted_sheet_name_char(ch) || matches!(ch, '\\' | '?')
}

/// Parse a defined name, optionally prefixed with a sheet name, the
/// `Sheet1!#REF!` that stands for a deleted cell of a sheet, a structured
/// reference that starts with the name of its table, or a reference to several
/// sheets such as `Jan:Mar!A1`. A word that starts a call or a sheet prefix is
/// not a name. The name of a function on a sheet is one, which
/// [`opened_arguments`] calls.
fn parse_name(input: &str) -> IResult<&str, Expr> {
    let (name, sheet) = opt(parse_sheet_prefix)(input)?;
    // What a name such as `'[1]Sheet1'!Rate` of another workbook stands for is not
    // known, and no error value may take its place.
    if sheet.as_ref().is_some_and(|sheet| sheet.contains('[')) {
        return Err(reference_error(name));
    }
    if sheet.is_some() && name.starts_with("#REF!") {
        return parse_error_literal(name);
    }
    if !name.starts_with(|c: char| c.is_alphabetic() || matches!(c, '_' | '\\')) {
        return Err(reference_error(name));
    }
    let rest = name.trim_start_matches(is_name_char);
    let is_call = sheet.is_none() && starts_arguments(&name[..name.len() - rest.len()], rest);
    let names_sheets = sheet.is_none()
        && rest.strip_prefix(':').is_some_and(|last| {
            let after = last.trim_start_matches(is_unquoted_sheet_name_char);
            after.len() < last.len() && after.starts_with('!')
        });
    if names_sheets {
        return parse_sheet_span(input);
    }
    let text = &input[..input.len() - rest.len()];
    if rest.starts_with('[') && sheet.is_none() {
        return parse_table_reference(Some(text), rest);
    }
    if rest.starts_with(['!', '[']) || is_call {
        return Err(reference_error(name));
    }
    Ok((rest, Expr::Name(text.to_string())))
}

/// Parse a primary that starts with `[`: a structured reference to the table
/// around the formula, or a name behind `[0]!`, which is the workbook of the
/// formula. A name of another workbook, as in `[1]!Rate`, has no tree.
fn parse_brackets(input: &str) -> IResult<&str, Expr> {
    if let Some(name) = input.strip_prefix("[0]!") {
        let rest = name.trim_start_matches(is_name_char);
        let is_name = name.starts_with(|c: char| c.is_alphabetic() || matches!(c, '_' | '\\'));
        if !is_name || rest.starts_with(['!', '[']) {
            return Err(reference_error(name));
        }
        let text = &input[..input.len() - rest.len()];
        return Ok((rest, Expr::Name(text.to_string())));
    }
    parse_table_reference(None, input)
}

/// Parse the bracketed part of a structured reference to `table`, such as
/// `[Qty]`, `[@Qty]`, `[#Totals]`, or `[[#Headers],[Qty]:[Price]]`.
fn parse_table_reference<'a>(table: Option<&str>, input: &'a str) -> IResult<&'a str, Expr> {
    let (inner, _) = char('[')(input)?;
    // A space elsewhere is part of a column name.
    let inner = match trim_multispace(inner) {
        items if items.starts_with('[') => items,
        _ => inner,
    };
    let (rest, rows, columns) = if let Some(rest) = inner.strip_prefix('@') {
        let rest = trim_multispace(rest);
        let (rest, columns) = match rest.as_bytes().first() {
            Some(b']') => (rest, None),
            Some(b'[') => parse_table_columns(rest)?,
            _ => {
                let (rest, column) = parse_column_name(rest)?;
                (rest, Some((column.clone(), column)))
            }
        };
        (rest, TableRows::ThisRow, columns)
    } else if inner.starts_with('#') {
        let (rest, rows) = parse_table_rows(inner)?;
        (rest, rows, None)
    } else if inner.starts_with('[') {
        let (rest, (rows, columns)) = parse_table_items(inner)?;
        (rest, rows, columns)
    } else if inner.starts_with(']') {
        (inner, TableRows::Data, None)
    } else {
        let (rest, column) = parse_column_name(inner)?;
        (rest, TableRows::Data, Some((column.clone(), column)))
    };
    let (rest, _) = char(']')(trim_multispace(rest))?;
    if rest.starts_with(|c: char| is_unquoted_sheet_name_char(c) || matches!(c, '!' | '\'' | '[')) {
        return Err(reference_error(rest));
    }
    let reference = TableReference {
        table: table.map(str::to_string),
        rows,
        columns,
    };
    Ok((rest, Expr::TableRef(Box::new(reference))))
}

type TableColumns = Option<(String, String)>;

/// Parse the bracketed items of a structured reference: the names of rows and
/// then the columns, separated by commas.
fn parse_table_items(input: &str) -> IResult<&str, (TableRows, TableColumns)> {
    let mut rest = input;
    let mut rows: Option<TableRows> = None;
    while let Some(item) = rest.strip_prefix('[').map(trim_multispace) {
        if !item.starts_with('#') {
            let (rest, columns) = parse_table_columns(rest)?;
            return Ok((rest, (rows.unwrap_or(TableRows::Data), columns)));
        }
        let (after, item) = parse_table_rows(item)?;
        rows = Some(match (rows, item) {
            (None, item) => item,
            (Some(TableRows::Headers), TableRows::Data) => TableRows::HeadersAndData,
            (Some(TableRows::Data), TableRows::Totals) => TableRows::DataAndTotals,
            _ => return Err(reference_error(rest)),
        });
        let (after, _) = char(']')(after)?;
        rest = trim_multispace(after);
        match rest.strip_prefix(',') {
            Some(next) => rest = trim_multispace(next),
            None => return Ok((rest, (rows.unwrap_or(TableRows::Data), None))),
        }
    }
    Err(reference_error(rest))
}

/// Parse one bracketed column name, or two with a colon between them.
fn parse_table_columns(input: &str) -> IResult<&str, TableColumns> {
    let (rest, first) = parse_bracketed_column(input)?;
    match trim_multispace(rest).strip_prefix(':') {
        Some(rest) => {
            let (rest, last) = parse_bracketed_column(trim_multispace(rest))?;
            Ok((rest, Some((first, last))))
        }
        None => Ok((rest, Some((first.clone(), first)))),
    }
}

fn parse_bracketed_column(input: &str) -> IResult<&str, String> {
    let (rest, _) = char('[')(input)?;
    let (rest, name) = parse_column_name(rest)?;
    let (rest, _) = char(']')(rest)?;
    Ok((rest, name))
}

/// Parse a column name up to the `]` behind it. An apostrophe stands before each
/// character with a meaning of its own.
fn parse_column_name(input: &str) -> IResult<&str, String> {
    let mut name = String::new();
    let mut chars = input.char_indices();
    while let Some((at, ch)) = chars.next() {
        match ch {
            ']' if !name.is_empty() => return Ok((&input[at..], name)),
            '[' | ']' => return Err(reference_error(input)),
            '\'' => match chars.next() {
                Some((_, escaped)) => name.push(escaped),
                None => return Err(reference_error(input)),
            },
            _ => name.push(ch),
        }
    }
    Err(reference_error(input))
}

/// Parse the name of the rows of a table, such as `#This Row`, in any case.
fn parse_table_rows(input: &str) -> IResult<&str, TableRows> {
    let end = input.find(']').unwrap_or(input.len());
    let (name, rest) = input.split_at(end);
    let name = name.trim_end_matches([' ', '\t', '\r', '\n']);
    let known = [
        ("#All", TableRows::All),
        ("#Data", TableRows::Data),
        ("#Headers", TableRows::Headers),
        ("#Totals", TableRows::Totals),
        ("#This Row", TableRows::ThisRow),
    ];
    let rows = known
        .into_iter()
        .find(|(text, _)| text.eq_ignore_ascii_case(name));
    match rows {
        Some((_, rows)) => Ok((rest, rows)),
        None => Err(reference_error(input)),
    }
}

fn reference_error(input: &str) -> nom::Err<nom::error::Error<&str>> {
    nom::Err::Error(nom::error::Error::new(input, ErrorKind::Verify))
}

/// Succeeds when no letter, digit, `_`, `.`, `$`, `!` or `(` follows, so that
/// `A:B1`, `A:B(` and `1:2A` are not read as whole-column or whole-row
/// references.
fn reference_end(input: &str) -> IResult<&str, ()> {
    match input.chars().next() {
        Some(c) if is_unquoted_sheet_name_char(c) || matches!(c, '$' | '!' | '(') => {
            Err(reference_error(input))
        }
        _ => Ok((input, ())),
    }
}

/// One to three column letters in either case, at most XFD, with an
/// optional `$`. Returns whether the `$` was present and the upper-case
/// column name.
fn parse_column_part(input: &str) -> IResult<&str, (bool, String)> {
    let (input, absolute) = map(opt(tag("$")), |o| o.is_some())(input)?;
    let (rest, letters) = take_while1(|c: char| c.is_ascii_alphabetic())(input)?;
    if reference_column(letters).is_none() {
        return Err(reference_error(input));
    }
    Ok((rest, (absolute, letters.to_ascii_uppercase())))
}

/// Row digits from 1 to 1,048,576, with an optional `$`. Returns whether
/// the `$` was present and the row.
fn parse_row_part(input: &str) -> IResult<&str, (bool, u32)> {
    let (input, absolute) = map(opt(tag("$")), |o| o.is_some())(input)?;
    let (rest, digits) = take_while1(|c: char| c.is_ascii_digit())(input)?;
    match reference_row(digits) {
        Some(row) => Ok((rest, (absolute, row))),
        None => Err(reference_error(input)),
    }
}

/// Parse a whole-column or whole-row reference. A first character check
/// keeps number literals and names from being scanned again.
fn parse_line_range(input: &str) -> IResult<&str, Expr> {
    let mut chars = input.chars();
    let candidate = match chars.next() {
        Some('\'' | '$') => true,
        Some(first) if is_unquoted_sheet_name_char(first) => {
            let rest = chars.as_str();
            let rest = rest.trim_start_matches(is_unquoted_sheet_name_char);
            rest.starts_with([':', '!'])
        }
        _ => false,
    };
    if !candidate {
        return Err(reference_error(input));
    }
    alt((parse_column_range, parse_row_range))(input)
}

/// Parse a whole-column reference such as `A:A`, `$A:$C` or
/// `Sheet1!B:B`, as a range over every row of those columns. The written
/// order is kept.
fn parse_column_range(input: &str) -> IResult<&str, Expr> {
    let (input, sheet) = opt(parse_sheet_prefix)(input)?;
    let (input, (first_absolute, first)) = parse_column_part(input)?;
    let (input, _) = char(':')(input)?;
    let (input, (second_absolute, second)) = parse_column_part(input)?;
    let (input, ()) = reference_end(input)?;
    Ok((
        input,
        range_on_sheets(
            CellReference {
                col: first,
                row: 1,
                abs_col: first_absolute,
                abs_row: false,
                sheet,
            },
            CellReference {
                col: second,
                row: MAX_ROWS,
                abs_col: second_absolute,
                abs_row: false,
                sheet: None,
            },
        ),
    ))
}

/// Parse a whole-row reference such as `1:1`, `$2:3` or `Sheet1!1:3`, as
/// a range over every column of those rows. The written order is kept.
fn parse_row_range(input: &str) -> IResult<&str, Expr> {
    let (input, sheet) = opt(parse_sheet_prefix)(input)?;
    let (input, (first_absolute, first)) = parse_row_part(input)?;
    let (input, _) = char(':')(input)?;
    let (input, (second_absolute, second)) = parse_row_part(input)?;
    let (input, ()) = reference_end(input)?;
    Ok((
        input,
        range_on_sheets(
            CellReference {
                col: "A".to_string(),
                row: first,
                abs_col: false,
                abs_row: first_absolute,
                sheet,
            },
            CellReference {
                col: "XFD".to_string(),
                row: second,
                abs_col: false,
                abs_row: second_absolute,
                sheet: None,
            },
        ),
    ))
}

/// Parse a sheet prefix like `Sheet1!` or `'Sheet Name'!`.
fn parse_sheet_prefix(input: &str) -> IResult<&str, String> {
    alt((parse_quoted_sheet_prefix, parse_unquoted_sheet_prefix))(input)
}

/// Parse an unquoted sheet prefix: `SheetName!`
fn parse_unquoted_sheet_prefix(input: &str) -> IResult<&str, String> {
    let (input, name) = terminated(take_while1(is_unquoted_sheet_name_char), tag("!"))(input)?;
    Ok((input, name.to_string()))
}

/// Parse a quoted sheet prefix: `'Sheet Name'!`
fn parse_quoted_sheet_prefix(input: &str) -> IResult<&str, String> {
    let (input, _) = tag("'")(input)?;
    let mut result = String::new();
    let mut remaining = input;
    loop {
        if remaining.is_empty() {
            return Err(nom::Err::Error(nom::error::Error::new(
                remaining,
                nom::error::ErrorKind::Tag,
            )));
        }
        if remaining.starts_with("''") {
            result.push('\'');
            remaining = &remaining[2..];
        } else if remaining.starts_with('\'') {
            remaining = &remaining[1..];
            break;
        } else {
            let c = remaining.chars().next().unwrap();
            result.push(c);
            remaining = &remaining[c.len_utf8()..];
        }
    }
    let (remaining, _) = tag("!")(remaining)?;
    Ok((remaining, result))
}

/// Parse a function call: `FUNCNAME(arg1, arg2, ...)`.
///
/// The recursive form of the calls that [`parse_expr`] parses, for the
/// `alt` oracle of the primary dispatch in tests.
#[cfg(test)]
fn parse_function_call(input: &str) -> IResult<&str, Expr> {
    let (mut input, name) = parse_function_head(input)?;
    if let Ok((remaining, _)) = char::<&str, nom::error::Error<&str>>(')')(input) {
        return Ok((
            remaining,
            Expr::Function {
                name: name.to_uppercase(),
                args: vec![],
            },
        ));
    }

    let mut args = Vec::new();
    let mut expecting_arg = true;
    loop {
        input = input.trim_start();
        if let Ok((remaining, _)) = char::<&str, nom::error::Error<&str>>(')')(input) {
            if expecting_arg {
                args.push(Expr::Missing);
            }
            input = remaining;
            break;
        }

        if let Ok((remaining, _)) = char::<&str, nom::error::Error<&str>>(',')(input) {
            args.push(Expr::Missing);
            input = remaining;
            expecting_arg = true;
            continue;
        }

        let (remaining, arg) = parse_expr_in(input, true)?;
        args.push(arg);
        input = remaining.trim_start();
        if let Ok((remaining, _)) = char::<&str, nom::error::Error<&str>>(',')(input) {
            input = remaining;
            expecting_arg = true;
        } else {
            let (remaining, _) = char(')')(input)?;
            input = remaining;
            break;
        }
    }
    Ok((
        input,
        Expr::Function {
            name: name.to_uppercase(),
            args,
        },
    ))
}

/// Parse the name of a function call and its `(`, and return the name with
/// the input after the `(` and any whitespace.
fn parse_function_head(input: &str) -> IResult<&str, &str> {
    // Function name: letters of any script, digits, underscores, dots (e.g.,
    // _xlfn.CONCAT)
    let (input, name) = recognize(pair(
        alt((alpha1, tag("_"), take_while1(char::is_alphabetic))),
        many0(alt((
            take_while1(|c: char| c.is_alphanumeric() || c == '_'),
            tag("."),
        ))),
    ))(input)?;
    if !starts_arguments(name, input) {
        return Err(reference_error(input));
    }
    let (input, _) = tuple((multispace0, char('('), multispace0))(input)?;
    Ok((input, name))
}

/// Parse a parenthesized expression.
///
/// The recursive form of the parentheses that [`parse_expr`] parses, for
/// the `alt` oracle of the primary dispatch in tests.
#[cfg(test)]
fn parse_paren_expr(input: &str) -> IResult<&str, Expr> {
    let (input, _) = char('(')(input)?;
    let (input, _) = multispace0(input)?;
    let (input, expr) = parse_expr(input)?;
    match tuple((multispace0, char(')')))(input) {
        Ok((input, _)) => Ok((input, Expr::Paren(Box::new(expr)))),
        Err(error) => {
            expr.release();
            Err(error)
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::formula::ast::{BinaryOperator, CellReference, Expr, UnaryOperator};

    #[test]
    fn numbers_are_cut_after_15_significant_digits() {
        for (literal, number) in [
            ("1.4999999999999998", 1.499_999_999_999_99),
            ("123456789012345678", 123_456_789_012_345_000.0),
            ("1234567890123456.75", 1_234_567_890_123_450.0),
            ("0.00012345678901234567", 0.000_123_456_789_012_345),
            ("1.23456789012345678E+20", 1.234_567_890_123_45E20),
            ("999999999999999", 999_999_999_999_999.0),
            ("000000000000000001.5", 1.5),
            (".1234567890123456", 0.123_456_789_012_345),
        ] {
            assert_eq!(parse_formula(literal).unwrap(), Expr::Number(number));
        }
    }

    #[test]
    fn literals_outside_the_exponents_of_excel_are_found() {
        let long_zero = format!("0.{}1", "0".repeat(309));
        let long_number = "1".repeat(309);
        for refused in [
            "1E308",
            "-1E308",
            "1.7976931348623157E308",
            "2e+308",
            "10E307",
            "0.1E309",
            "0E400",
            "1E-310",
            "9.9E-310",
            "10E-311",
            "0.0000001E-305",
            "1E-0310",
            "0E-309",
            "0E-310",
            "0E-400",
            "1E99999999999999999999",
            ".5E309",
            "5.E308",
            "{1,1E308}",
            "\"1\"&1E308",
            "IF(A1>1E308,'1E308'!A1,1)",
            "Table1[[#This Row],[a'[]]]+1E308",
            &long_zero,
            &long_number,
        ] {
            assert!(
                matches!(
                    check_literal_exponents(refused),
                    Err(Error::InvalidArgument(_))
                ),
                "{refused}"
            );
        }
        let long_text = format!("\"{long_number}\"&A1");
        for accepted in [
            "9.99999999999999E307",
            "9.999999999999999E307",
            "0.1E308",
            "0E308",
            "0E307",
            "1E0307",
            "1E-309",
            "5E-309",
            "100E-311",
            "2.2250738585072014E-308",
            "\"1E308\"",
            "\"a\"\"1E308\"",
            "'1E308'!A1",
            "'It''s 1E308'!A1",
            "1E308!A1",
            "AE308+$E$308",
            "X1E308+_1E308",
            "Table1[1E308]",
            "Table1['[1E308]",
            "[1E308.xlsx]Sheet1!A1",
            "Table1[[#This Row],[1E308]]",
            "\u{e9}1E308",
            "1E+30+308",
            "",
            &long_text,
        ] {
            assert!(check_literal_exponents(accepted).is_ok(), "{accepted}");
        }
    }

    thread_local! {
        static ALL_PRIMARY_ALTERNATIVES: std::cell::Cell<bool> =
            const { std::cell::Cell::new(false) };
    }

    /// Whether `parse_primary` tries every alternative with `alt`, as the
    /// oracle for its first-character dispatch.
    pub(super) fn all_primary_alternatives() -> bool {
        ALL_PRIMARY_ALTERNATIVES.with(std::cell::Cell::get)
    }

    /// Parses `input` with the dispatching `parse_primary` and with every
    /// alternative tried, and checks that both give the same result.
    fn assert_primary_dispatch_matches(input: &str) {
        let dispatched = parse_expr(input);
        ALL_PRIMARY_ALTERNATIVES.with(|all| all.set(true));
        let reference = parse_expr(input);
        ALL_PRIMARY_ALTERNATIVES.with(|all| all.set(false));
        assert_eq!(dispatched, reference, "{input:?}");
    }

    #[test]
    fn primary_dispatch_matches_every_alternative() {
        // Every first-character class that some alternative accepts or
        // rejects, including non-ASCII letters and whitespace.
        const ALPHABET: [char; 20] = [
            '(', ')', '"', '#', 'A', 't', 'F', '_', '$', '\'', '!', ':', '1', ',', ' ', '\u{e9}',
            '[', ']', '@', '\\',
        ];
        let mut checked = 0_u64;
        let mut buffer = String::new();
        for len in 0..=4_u32 {
            for mut code in 0..(ALPHABET.len() as u64).pow(len) {
                buffer.clear();
                for _ in 0..len {
                    buffer.push(ALPHABET[(code % ALPHABET.len() as u64) as usize]);
                    code /= ALPHABET.len() as u64;
                }
                assert_primary_dispatch_matches(&buffer);
                checked += 1;
            }
        }
        assert_eq!(checked, 168_421);

        const TOKENS: [&str; 52] = [
            "SUM(",
            "TRUE",
            "false",
            "Sheet1!",
            "'My Sheet'!",
            "A1",
            "$B$2",
            "XFD",
            "1:2",
            "A:A",
            "#N/A",
            "#DIV/0!",
            "\"x\"",
            "1.5e3",
            "_xlfn.",
            "\u{e9}",
            "\u{d55c}",
            "(",
            ")",
            ",",
            "+",
            "-",
            "*",
            "&",
            "<=",
            "%",
            " ",
            ":",
            "!",
            "$",
            "1",
            "_",
            "'",
            "2019!",
            "t",
            "F",
            "IF(",
            "x1!",
            "\u{3000}",
            "#",
            ".",
            ".5",
            "Rate1",
            "Data.1!",
            "[",
            "]",
            "Jan:Mar!",
            "'Jan:Mar'!",
            "Sales[Qty]",
            "[#Data]",
            "[0]!",
            "#REF!",
        ];
        let mut generator = FormulaGenerator(0xd15b_a7c4_u64);
        for _ in 0..50_000 {
            buffer.clear();
            for _ in 0..generator.below(12) {
                buffer.push_str(TOKENS[generator.below(TOKENS.len() as u64) as usize]);
            }
            assert_primary_dispatch_matches(&buffer);
        }
        for _ in 0..5_000 {
            buffer.clear();
            generator.expr(&mut buffer, 6);
            assert_primary_dispatch_matches(&buffer);
        }
    }

    /// Recursive reference for `Expr::structural_metrics`.
    fn reference_metrics(expr: &Expr, depth: u64, chain: u64) -> (u64, u64, u64) {
        let combine = |acc: (u64, u64, u64), child: (u64, u64, u64)| {
            (acc.0 + child.0, acc.1.max(child.1), acc.2.max(child.2))
        };
        let own = (1, depth, 0);
        match expr {
            Expr::Function { args, .. } => args.iter().fold(own, |acc, arg| {
                combine(acc, reference_metrics(arg, depth + 1, 0))
            }),
            Expr::BinaryOp { left, right, .. } => {
                let chain = chain + 1;
                let acc = combine((1, depth, chain), reference_metrics(left, depth, chain));
                combine(acc, reference_metrics(right, depth, 0))
            }
            Expr::UnaryOp { operand, .. } | Expr::Paren(operand) => {
                combine(own, reference_metrics(operand, depth + 1, 0))
            }
            Expr::ReferenceOp { left, right, .. } => {
                let chain = chain + 1;
                let acc = combine((1, depth, chain), reference_metrics(left, depth, chain));
                combine(acc, reference_metrics(right, depth, 0))
            }
            Expr::Call { callee, args } => args.iter().fold(
                combine(own, reference_metrics(callee, depth + 1, 0)),
                |acc, arg| combine(acc, reference_metrics(arg, depth + 1, 0)),
            ),
            Expr::Array(array) => (1 + array.values().len() as u64, depth, 0),
            _ => own,
        }
    }

    #[test]
    fn structural_metrics_match_reference_beyond_inline_stack() {
        let wide = format!(
            "SUM({})",
            (1..=40)
                .map(|n| n.to_string())
                .collect::<Vec<_>>()
                .join(",")
        );
        let chain = (1..=60)
            .map(|n| format!("A{n}"))
            .collect::<Vec<_>>()
            .join("+");
        let nested_wide = format!("IF(1>0,{wide},-({chain}))*ROUND(1.5,0)");
        let deep = format!("{}1{}", "(".repeat(40), ")".repeat(40));
        for formula in [
            "1",
            "SUM(1,2,3,4,5)",
            "ABS(-42)+SQRT(81)",
            wide.as_str(),
            chain.as_str(),
            nested_wide.as_str(),
            deep.as_str(),
        ] {
            let expr = parse_formula(formula).unwrap();
            assert_eq!(
                expr.structural_metrics(),
                reference_metrics(&expr, 1, 0),
                "{formula}"
            );
        }
    }

    #[test]
    fn lexical_metrics_ascii_fast_path_matches_char_path() {
        for formula in [
            "SUM(1,2,3)",
            "IF(A1>=2,\"a\"\"b\",'My Sheet'!B2)&C3%",
            "--+-1^2*3/4-5<>6",
            "#N/A+#DIV/0!",
            "((((1)))) , ((2))",
            "\t1 +\r\n2\x0b+\x0c3",
        ] {
            assert!(formula.is_ascii());
            assert_eq!(
                lexical_metrics(formula),
                lexical_metrics_chars(formula.chars()),
                "{formula:?}"
            );
        }
        // Non-ASCII input still uses the char path.
        let unicode = "SUM(\u{3000}1,\"\u{d55c}\")";
        assert_eq!(
            lexical_metrics(unicode),
            lexical_metrics_chars(unicode.chars())
        );
    }

    /// The lexical scan as it was with one fixed 129-entry array per frame
    /// field; the oracle for `lexical_metrics_chars`.
    fn reference_lexical_metrics_chars(chars: impl Iterator<Item = char>) -> (u64, u64, u64) {
        let mut tokens = 0_u64;
        let mut max_binary_chain = 0_u64;
        let mut binary_chains = [0_u64; 129];
        let mut expects_operand = [true; 129];
        // Depth of an operand that starts fresh in each frame, the depth of the
        // node that opened each frame, and the deepest node seen in each frame.
        let mut operand_base = [1_u64; 129];
        let mut opener_depth = [1_u64; 129];
        let mut frame_peak = [1_u64; 129];
        // Depth of the next primary in the current frame (base plus prefixes),
        // the deepest node of the last completed operand (postfix `%` wraps
        // it), and the deepest node overall.
        let mut depth = 1_u64;
        let mut operand_peak = 1_u64;
        let mut max_depth = 1_u64;
        let mut frame = 0_usize;
        let mut chars = chars.peekable();

        // A completed primary sits at the current depth.
        macro_rules! complete_primary {
            () => {{
                operand_peak = depth;
                frame_peak[frame] = frame_peak[frame].max(depth);
                max_depth = max_depth.max(depth);
            }};
        }

        while let Some(ch) = chars.next() {
            if ch.is_whitespace() {
                continue;
            }
            tokens = tokens.saturating_add(1);
            match ch {
                '"' => {
                    while let Some(current) = chars.next() {
                        if current == '"' {
                            if chars.peek().is_some_and(|next| *next == '"') {
                                chars.next();
                            } else {
                                break;
                            }
                        }
                    }
                    complete_primary!();
                    expects_operand[frame] = false;
                }
                '\'' => {
                    while let Some(current) = chars.next() {
                        if current == '\'' {
                            if chars.peek().is_some_and(|next| *next == '\'') {
                                chars.next();
                            } else {
                                break;
                            }
                        }
                    }
                    if chars.peek().is_some_and(|next| *next == '!') {
                        chars.next();
                    }
                    complete_primary!();
                    expects_operand[frame] = false;
                }
                '(' => {
                    let opener = depth;
                    depth = depth.saturating_add(1);
                    max_depth = max_depth.max(depth);
                    if frame < 128 {
                        frame += 1;
                        binary_chains[frame] = 0;
                        expects_operand[frame] = true;
                        operand_base[frame] = depth;
                        opener_depth[frame] = opener;
                        frame_peak[frame] = depth;
                    }
                }
                ')' => {
                    max_binary_chain = max_binary_chain.max(binary_chains[frame]);
                    // The closed group is the operand that a following `%` wraps.
                    operand_peak = frame_peak[frame];
                    depth = opener_depth[frame];
                    frame = frame.saturating_sub(1);
                    frame_peak[frame] = frame_peak[frame].max(operand_peak);
                    expects_operand[frame] = false;
                }
                '+' | '-' => {
                    if expects_operand[frame] {
                        depth = depth.saturating_add(1);
                        max_depth = max_depth.max(depth);
                    } else {
                        binary_chains[frame] = binary_chains[frame].saturating_add(1);
                        max_binary_chain = max_binary_chain.max(binary_chains[frame]);
                        expects_operand[frame] = true;
                        depth = operand_base[frame];
                    }
                }
                '#' => {
                    while chars.peek().is_some_and(|next| {
                        next.is_alphanumeric() || matches!(*next, '#' | '/' | '!' | '?')
                    }) {
                        chars.next();
                    }
                    complete_primary!();
                    expects_operand[frame] = false;
                }
                c if c.is_alphanumeric() || matches!(c, '_' | '$' | '.') => {
                    while chars.peek().is_some_and(|next| {
                        next.is_alphanumeric()
                            || matches!(*next, '_' | '$' | '.' | '\'' | '!' | '?' | '#')
                    }) {
                        chars.next();
                    }
                    complete_primary!();
                    expects_operand[frame] = false;
                }
                '<' | '>' => {
                    binary_chains[frame] = binary_chains[frame].saturating_add(1);
                    max_binary_chain = max_binary_chain.max(binary_chains[frame]);
                    if chars.peek().is_some_and(|next| matches!(*next, '=' | '>')) {
                        chars.next();
                    }
                    depth = operand_base[frame];
                    expects_operand[frame] = true;
                }
                '*' | '/' | '^' | '&' | '=' => {
                    binary_chains[frame] = binary_chains[frame].saturating_add(1);
                    max_binary_chain = max_binary_chain.max(binary_chains[frame]);
                    depth = operand_base[frame];
                    expects_operand[frame] = true;
                }
                ',' => {
                    max_binary_chain = max_binary_chain.max(binary_chains[frame]);
                    binary_chains[frame] = 0;
                    expects_operand[frame] = true;
                    depth = operand_base[frame];
                }
                ':' => {
                    // A range is one primary, so its end keeps the start's depth.
                    expects_operand[frame] = true;
                }
                '%' => {
                    expects_operand[frame] = false;
                    operand_peak = operand_peak.saturating_add(1);
                    frame_peak[frame] = frame_peak[frame].max(operand_peak);
                    max_depth = max_depth.max(operand_peak);
                }
                _ => {}
            }
        }
        max_binary_chain = max_binary_chain.max(binary_chains[frame]);

        (tokens, max_depth, max_binary_chain)
    }

    #[test]
    fn lexical_metrics_match_reference() {
        const ALPHABET: [char; 10] = ['(', ')', '+', '-', '1', 'A', '%', ',', '"', '*'];
        let mut checked = 0_u64;
        let mut buffer = ['\0'; 7];
        for len in 0..=buffer.len() {
            let mut digits = [0_usize; 7];
            loop {
                for (slot, &digit) in buffer.iter_mut().zip(&digits[..len]) {
                    *slot = ALPHABET[digit];
                }
                let formula = &buffer[..len];
                assert_eq!(
                    lexical_metrics_chars(formula.iter().copied()),
                    reference_lexical_metrics_chars(formula.iter().copied()),
                    "{formula:?}"
                );
                checked += 1;
                let mut position = 0;
                while position < len && digits[position] == ALPHABET.len() - 1 {
                    digits[position] = 0;
                    position += 1;
                }
                if position == len {
                    break;
                }
                digits[position] += 1;
            }
        }
        assert_eq!(checked, 11_111_111);

        const RANDOM_ALPHABET: [char; 30] = [
            '(', ')', '+', '-', '1', 'A', '%', ',', '"', '*', '\'', '!', '#', '/', ':', '<', '>',
            '=', '&', '^', ' ', '\t', '$', '.', '_', '?', 'x', '\u{3000}', '\u{d55c}', '\u{e9}',
        ];
        let mut generator = FormulaGenerator(0x5eed_f0a1_u64);
        for _ in 0..100_000 {
            let mut formula = String::new();
            let (open, close) = match generator.below(4) {
                0 => (0, 0),
                1 => (200, 0),
                2 => (200, generator.below(101) as usize),
                _ => {
                    let depth = generator.below(141) as usize;
                    (depth, depth)
                }
            };
            formula.push_str(&"(".repeat(open));
            let body = generator.below((301 - open - close) as u64);
            for _ in 0..body {
                formula.push(RANDOM_ALPHABET[generator.below(30) as usize]);
            }
            formula.push_str(&")".repeat(close));
            assert!(formula.chars().count() <= 300);
            let expected = reference_lexical_metrics_chars(formula.chars());
            assert_eq!(lexical_metrics(&formula), expected, "{formula:?}");
            assert_eq!(
                lexical_metrics_chars(formula.chars()),
                expected,
                "{formula:?}"
            );
        }
    }

    #[test]
    fn deep_parentheses_rejected_before_parse() {
        let (deep, widest) = on_small_stack(64, || {
            let deep = "(".repeat(100_000);
            let metrics = lexical_metrics(&deep);
            assert_eq!(metrics, reference_lexical_metrics_chars(deep.chars()));
            assert_eq!(metrics, (100_000, 100_001, 0));
            let default_error = parse_formula(&deep).unwrap_err();

            // The widest input the ceilings allow reaches the nesting check.
            let limits = FormulaLimits {
                per_formula_input_bytes: FormulaBudget::HARD_PER_FORMULA_INPUT_BYTES,
                ..FormulaLimits::secure_default()
            };
            let budget = FormulaBudget::for_parse(limits).unwrap();
            let widest = "(".repeat(65_536);
            let widest_error = parse_formula_with_budget(&widest, &budget).unwrap_err();
            (default_error, widest_error)
        });
        let deep = deep.resource_metadata().unwrap();
        assert_eq!(
            (deep.dimension_code(), deep.limit(), deep.observed()),
            ("input_bytes", 32_768, 100_000)
        );
        let widest = widest.resource_metadata().unwrap();
        assert_eq!(
            (widest.dimension_code(), widest.limit(), widest.observed()),
            ("nesting_depth", 64, 65_537)
        );
    }

    #[test]
    fn formula_limits_reject_deep_recursive_inputs_before_parsing() {
        let exact = format!("{}1{}", "(".repeat(63), ")".repeat(63));
        assert!(parse_formula(&exact).is_ok());

        let over = format!("{}1{}", "(".repeat(64), ")".repeat(64));
        let error = parse_formula(&over).unwrap_err();
        assert_eq!(
            error.resource_metadata().unwrap().dimension_code(),
            "nesting_depth"
        );

        let unary_over = format!("{}1", "-".repeat(64));
        let error = parse_formula(&unary_over).unwrap_err();
        assert_eq!(
            error.resource_metadata().unwrap().dimension_code(),
            "nesting_depth"
        );

        let postfix_exact = format!("1{}", "%".repeat(63));
        assert!(parse_formula(&postfix_exact).is_ok());
        let postfix_over = format!("1{}", "%".repeat(64));
        assert_eq!(
            parse_formula(&postfix_over)
                .unwrap_err()
                .resource_metadata()
                .unwrap()
                .dimension_code(),
            "nesting_depth"
        );

        let nested = |depth: usize| {
            let mut formula = "'Odd)(Sheet'!A1".to_string();
            for _ in 0..depth {
                formula = format!("SUM({formula})");
            }
            formula
        };
        assert!(parse_formula(&nested(63)).is_ok());
        assert_eq!(
            parse_formula(&nested(64))
                .unwrap_err()
                .resource_metadata()
                .unwrap()
                .dimension_code(),
            "nesting_depth"
        );
    }

    /// Run `f` on a thread with a `stack_kib` KiB stack and return its result.
    fn on_small_stack<T: Send + 'static>(
        stack_kib: usize,
        f: impl FnOnce() -> T + Send + 'static,
    ) -> T {
        std::thread::Builder::new()
            .stack_size(stack_kib * 1024)
            .spawn(f)
            .unwrap()
            .join()
            .unwrap()
    }

    #[test]
    fn interleaved_unary_and_parentheses_are_rejected_before_recursion() {
        let unary_paren = format!(
            "{}1{}",
            format!("{}(", "-".repeat(63)).repeat(63),
            ")".repeat(63)
        );
        let unary_function = format!(
            "{}1{}",
            format!("{}ABS(", "-".repeat(63)).repeat(63),
            ")".repeat(63)
        );
        let percent_paren = format!(
            "{}1{}",
            "(".repeat(63),
            format!("){}", "%".repeat(63)).repeat(63)
        );
        for formula in [unary_paren, unary_function, percent_paren] {
            let error = on_small_stack(256, move || parse_formula(&formula).unwrap_err());
            let metadata = error.resource_metadata().unwrap();
            assert_eq!(metadata.dimension_code(), "nesting_depth");
            assert_eq!(metadata.limit(), 64);
        }
    }

    #[test]
    fn deepest_accepted_formulas_parse_evaluate_clone_and_drop_on_bounded_stack() {
        let deepest = [
            format!("{}1{}", "(".repeat(63), ")".repeat(63)),
            format!("{}1", "-".repeat(63)),
            format!("1{}", "%".repeat(63)),
            format!("{}1{}", "SUM(".repeat(63), ")".repeat(63)),
            format!("{}-1{}", "-(".repeat(31), ")".repeat(31)),
            format!("{}1{}%", "(".repeat(31), ")%".repeat(31)),
            format!("{}1{}", "-(".repeat(21), ")%".repeat(21)),
            format!("-{}1{}", "-ABS(".repeat(31), ")".repeat(31)),
        ];
        for formula in deepest {
            let over = if formula.starts_with('1') {
                format!("{formula}%")
            } else {
                format!("-{formula}")
            };
            let rejected = parse_formula(&over).unwrap_err();
            assert_eq!(
                rejected.resource_metadata().unwrap().dimension_code(),
                "nesting_depth",
                "{over}"
            );

            // The recursive descent uses about 4.7 KiB per nesting level in
            // optimized builds (about 300 KiB at depth 64); unoptimized
            // frames are several times larger.
            let stack_kib = if cfg!(debug_assertions) { 4096 } else { 512 };
            on_small_stack(stack_kib, move || {
                let expr = parse_formula(&formula).unwrap();
                assert_eq!(expr.structural_metrics().1, 64, "{formula}");
                let snapshot = crate::formula::eval::CellSnapshot::new("Sheet1".to_string());
                crate::formula::eval::evaluate(&expr, &snapshot).unwrap();
                let copy = expr.clone();
                assert!(!format!("{copy:?}").is_empty());
                drop(copy);
                drop(expr);
            });
        }
    }

    #[test]
    fn trusted_ceiling_formulas_evaluate_and_release_on_small_stack() {
        let nested = [
            format!("{}1{}", "(".repeat(127), ")".repeat(127)),
            format!("{}1", "-".repeat(127)),
            format!("1{}", "%".repeat(127)),
            format!("{}1{}", "SUM(".repeat(127), ")".repeat(127)),
            format!("{}-1{}", "-(".repeat(63), ")".repeat(63)),
            format!("-{}1{}", "-ABS(".repeat(63), ")".repeat(63)),
        ];
        let chain = |operands: usize| vec!["1"; operands].join("+");
        // Four parenthesized chains nested through their first operands: a
        // tree about 16,000 levels deep within the input and node limits.
        let mut deepest = chain(4_000);
        for _ in 0..3 {
            deepest = format!("({deepest})+{}", chain(3_999));
        }
        // Parsing and evaluating these needed about 450 KiB unoptimized and
        // under 128 KiB optimized when this test was written; the recursive
        // parser and evaluator before it needed 2 to 4 MiB unoptimized.
        let stack_kib = if cfg!(debug_assertions) { 1024 } else { 256 };
        on_small_stack(stack_kib, move || {
            // A new workbook is trusted, so the hard formula ceilings apply.
            let workbook = crate::workbook::Workbook::new();
            for formula in nested {
                let value = workbook.evaluate_formula("Sheet1", &formula);
                assert!(
                    matches!(value, Ok(crate::cell::CellValue::Number(_))),
                    "{formula}"
                );
            }
            assert_eq!(
                workbook.evaluate_formula("Sheet1", &chain(1_024)).unwrap(),
                crate::cell::CellValue::Number(1_024.0)
            );
            for formula in [chain(4_097), deepest] {
                let error = workbook.evaluate_formula("Sheet1", &formula).unwrap_err();
                let metadata = error.resource_metadata().unwrap();
                assert_eq!(metadata.dimension_code(), "nesting_depth");
                assert_eq!(metadata.limit(), 1_024);
            }
        });
    }

    /// Deterministic generator of syntactically valid formulas.
    struct FormulaGenerator(u64);

    impl FormulaGenerator {
        fn below(&mut self, bound: u64) -> u64 {
            self.0 = self
                .0
                .wrapping_mul(6_364_136_223_846_793_005)
                .wrapping_add(1_442_695_040_888_963_407);
            (self.0 >> 33) % bound
        }

        fn expr(&mut self, out: &mut String, budget: u32) {
            const OPERATORS: [&str; 10] = ["+", "-", "*", "/", "^", "&", "<=", "=", "<>", ">"];
            for index in 0..=self.below(3) {
                if index > 0 {
                    out.push_str(OPERATORS[self.below(10) as usize]);
                }
                self.operand(out, budget);
            }
        }

        fn operand(&mut self, out: &mut String, budget: u32) {
            for _ in 0..self.below(3) {
                out.push(if self.below(2) == 0 { '-' } else { '+' });
            }
            let choices = if budget == 0 { 5 } else { 8 };
            match self.below(choices) {
                0 => out.push('1'),
                1 => out.push_str("A1"),
                2 => out.push_str("A1:B2"),
                3 => out.push_str("\"x\""),
                4 => out.push_str("'S'!A1"),
                5 => {
                    out.push('(');
                    self.expr(out, budget - 1);
                    out.push(')');
                }
                6 => {
                    out.push_str("SUM(");
                    for index in 0..=self.below(3) {
                        if index > 0 {
                            out.push(',');
                        }
                        self.expr(out, budget - 1);
                    }
                    out.push(')');
                }
                _ => out.push_str("PI()"),
            }
            for _ in 0..self.below(3) {
                out.push('%');
            }
        }
    }

    #[test]
    fn lexical_depth_bounds_ast_depth() {
        let mut generator = FormulaGenerator(0x9e37_79b9_7f4a_7c15);
        let mut checked = 0;
        for _ in 0..20_000 {
            let mut formula = String::new();
            generator.expr(&mut formula, 6);
            if let Ok(("", expr)) = parse_expr(&formula) {
                let (_, lexical_depth, _) = lexical_metrics(&formula);
                let (_, ast_depth, _) = expr.structural_metrics();
                assert!(
                    lexical_depth >= ast_depth,
                    "{formula}: {lexical_depth} < {ast_depth}"
                );
                checked += 1;
            }
        }
        assert!(checked > 15_000, "only {checked} formulas parsed");
    }

    #[test]
    fn formula_input_and_binary_chain_boundaries_are_exact() {
        let exact_input = format!("\"{}\"", "a".repeat(32_766));
        assert!(parse_formula(&exact_input).is_ok());
        let over_input = format!("\"{}\"", "a".repeat(32_767));
        let error = parse_formula(&over_input).unwrap_err();
        assert_eq!(
            error.resource_metadata().unwrap().dimension_code(),
            "input_bytes"
        );
        let padded = format!("{}1", " ".repeat(32_768));
        assert_eq!(
            parse_formula(&padded)
                .unwrap_err()
                .resource_metadata()
                .unwrap()
                .dimension_code(),
            "input_bytes"
        );

        let exact_chain = std::iter::repeat_n("1", 513).collect::<Vec<_>>().join("+");
        assert!(parse_formula(&exact_chain).is_ok());
        let over_chain = std::iter::repeat_n("1", 514).collect::<Vec<_>>().join("+");
        let error = parse_formula(&over_chain).unwrap_err();
        assert_eq!(
            error.resource_metadata().unwrap().dimension_code(),
            "nesting_depth"
        );

        let independent_args = std::iter::repeat_n("1+1", 513)
            .collect::<Vec<_>>()
            .join(",");
        assert!(parse_formula(&format!("F({independent_args})")).is_ok());
    }

    #[test]
    fn token_and_ast_node_boundaries_are_exact() {
        let exact = FormulaLimits {
            per_formula_tokens: 3,
            per_formula_ast_nodes: 3,
            operation_tokens: 3,
            operation_ast_nodes: 3,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_parse(exact).unwrap();
        assert!(parse_formula_with_budget("1+1", &budget).is_ok());

        let token_over = FormulaLimits {
            per_formula_tokens: 2,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_parse(token_over).unwrap();
        let error = parse_formula_with_budget("1+1", &budget).unwrap_err();
        assert_eq!(
            error.resource_metadata().unwrap().dimension_code(),
            "token_count"
        );
        assert_eq!(error.resource_metadata().unwrap().observed(), 3);

        let node_over = FormulaLimits {
            per_formula_ast_nodes: 2,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_parse(node_over).unwrap();
        let error = parse_formula_with_budget("1+1", &budget).unwrap_err();
        assert_eq!(
            error.resource_metadata().unwrap().dimension_code(),
            "node_count"
        );
        assert_eq!(error.resource_metadata().unwrap().observed(), 3);

        let independent = FormulaLimits {
            per_formula_nesting_depth: 1,
            per_formula_binary_chain_depth: 1,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_parse(independent).unwrap();
        assert!(parse_formula_with_budget("1+2", &budget).is_ok());

        let chain_over = FormulaLimits {
            per_formula_binary_chain_depth: 0,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_parse(chain_over).unwrap();
        let error = parse_formula_with_budget("1+2", &budget).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.dimension_code(), "nesting_depth");
        assert_eq!((metadata.limit(), metadata.observed()), (0, 1));
    }

    #[test]
    fn shared_parse_budget_cannot_be_reset_between_calls() {
        let limits = FormulaLimits {
            operation_input_bytes: 3,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_parse(limits).unwrap();
        assert!(parse_formula_with_budget("1", &budget).is_ok());
        assert!(parse_formula_with_budget("22", &budget).is_ok());
        let error = parse_formula_with_budget("3", &budget).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.dimension_code(), "input_bytes");
        assert_eq!((metadata.limit(), metadata.observed()), (3, 4));
    }

    #[test]
    fn test_parse_integer() {
        let result = parse_formula("42").unwrap();
        assert_eq!(result, Expr::Number(42.0));
    }

    #[test]
    fn test_parse_decimal() {
        let result = parse_formula("3.15").unwrap();
        assert_eq!(result, Expr::Number(3.15));
    }

    #[test]
    fn test_parse_scientific_number_literals() {
        for (formula, expected) in [
            ("1E5", 100_000.0),
            ("1e5", 100_000.0),
            ("1.5E+2", 150.0),
            ("2E-3", 0.002),
        ] {
            assert_eq!(parse_formula(formula).unwrap(), Expr::Number(expected));
        }
    }

    #[test]
    fn test_reject_incomplete_scientific_number_literals() {
        for formula in ["1E", "1E+", "1E-"] {
            assert!(parse_formula(formula).is_err(), "{formula} should fail");
        }
    }

    #[test]
    fn test_parse_negative_number() {
        let result = parse_formula("-5").unwrap();
        assert_eq!(
            result,
            Expr::UnaryOp {
                op: UnaryOperator::Neg,
                operand: Box::new(Expr::Number(5.0)),
            }
        );
    }

    #[test]
    fn test_parse_string() {
        let result = parse_formula("\"hello\"").unwrap();
        assert_eq!(result, Expr::String("hello".to_string()));
    }

    #[test]
    fn test_parse_empty_string() {
        let result = parse_formula("\"\"").unwrap();
        assert_eq!(result, Expr::String(String::new()));
    }

    #[test]
    fn test_parse_true() {
        let result = parse_formula("TRUE").unwrap();
        assert_eq!(result, Expr::Bool(true));
    }

    #[test]
    fn test_parse_false() {
        let result = parse_formula("FALSE").unwrap();
        assert_eq!(result, Expr::Bool(false));
    }

    #[test]
    fn test_parse_error_div0() {
        let result = parse_formula("#DIV/0!").unwrap();
        assert_eq!(result, Expr::Error("#DIV/0!".to_string()));
    }

    #[test]
    fn test_parse_error_na() {
        let result = parse_formula("#N/A").unwrap();
        assert_eq!(result, Expr::Error("#N/A".to_string()));
    }

    #[test]
    fn test_parse_cell_ref() {
        let result = parse_formula("A1").unwrap();
        assert_eq!(
            result,
            Expr::CellRef(CellReference {
                col: "A".to_string(),
                row: 1,
                abs_col: false,
                abs_row: false,
                sheet: None,
            })
        );
    }

    #[test]
    fn test_parse_abs_cell_ref() {
        let result = parse_formula("$A$1").unwrap();
        assert_eq!(
            result,
            Expr::CellRef(CellReference {
                col: "A".to_string(),
                row: 1,
                abs_col: true,
                abs_row: true,
                sheet: None,
            })
        );
    }

    #[test]
    fn test_parse_mixed_cell_ref() {
        let result = parse_formula("$A1").unwrap();
        assert_eq!(
            result,
            Expr::CellRef(CellReference {
                col: "A".to_string(),
                row: 1,
                abs_col: true,
                abs_row: false,
                sheet: None,
            })
        );
    }

    #[test]
    fn test_parse_range() {
        let result = parse_formula("A1:B10").unwrap();
        assert_eq!(
            result,
            Expr::Range {
                start: CellReference {
                    col: "A".to_string(),
                    row: 1,
                    abs_col: false,
                    abs_row: false,
                    sheet: None,
                },
                end: CellReference {
                    col: "B".to_string(),
                    row: 10,
                    abs_col: false,
                    abs_row: false,
                    sheet: None,
                },
            }
        );
    }

    #[test]
    fn test_parse_addition() {
        let result = parse_formula("1+2").unwrap();
        assert_eq!(
            result,
            Expr::BinaryOp {
                op: BinaryOperator::Add,
                left: Box::new(Expr::Number(1.0)),
                right: Box::new(Expr::Number(2.0)),
            }
        );
    }

    #[test]
    fn test_parse_subtraction() {
        let result = parse_formula("5-3").unwrap();
        assert_eq!(
            result,
            Expr::BinaryOp {
                op: BinaryOperator::Sub,
                left: Box::new(Expr::Number(5.0)),
                right: Box::new(Expr::Number(3.0)),
            }
        );
    }

    #[test]
    fn test_parse_multiplication() {
        let result = parse_formula("2*3").unwrap();
        assert_eq!(
            result,
            Expr::BinaryOp {
                op: BinaryOperator::Mul,
                left: Box::new(Expr::Number(2.0)),
                right: Box::new(Expr::Number(3.0)),
            }
        );
    }

    #[test]
    fn test_parse_division() {
        let result = parse_formula("10/2").unwrap();
        assert_eq!(
            result,
            Expr::BinaryOp {
                op: BinaryOperator::Div,
                left: Box::new(Expr::Number(10.0)),
                right: Box::new(Expr::Number(2.0)),
            }
        );
    }

    #[test]
    fn test_precedence_mul_over_add() {
        // "1+2*3" should parse as Add(1, Mul(2, 3))
        let result = parse_formula("1+2*3").unwrap();
        assert_eq!(
            result,
            Expr::BinaryOp {
                op: BinaryOperator::Add,
                left: Box::new(Expr::Number(1.0)),
                right: Box::new(Expr::BinaryOp {
                    op: BinaryOperator::Mul,
                    left: Box::new(Expr::Number(2.0)),
                    right: Box::new(Expr::Number(3.0)),
                }),
            }
        );
    }

    #[test]
    fn test_precedence_parens() {
        // "(1+2)*3" should parse as Mul(Paren(Add(1, 2)), 3)
        let result = parse_formula("(1+2)*3").unwrap();
        assert_eq!(
            result,
            Expr::BinaryOp {
                op: BinaryOperator::Mul,
                left: Box::new(Expr::Paren(Box::new(Expr::BinaryOp {
                    op: BinaryOperator::Add,
                    left: Box::new(Expr::Number(1.0)),
                    right: Box::new(Expr::Number(2.0)),
                }))),
                right: Box::new(Expr::Number(3.0)),
            }
        );
    }

    #[test]
    fn test_parse_function_no_args() {
        let result = parse_formula("NOW()").unwrap();
        assert_eq!(
            result,
            Expr::Function {
                name: "NOW".to_string(),
                args: vec![],
            }
        );
    }

    #[test]
    fn parsed_function_arguments_keep_no_spare_capacity() {
        for formula in ["F(1)", "F(1,2,3,4,5)", "F(G(H(1)),,2)"] {
            let mut stack = vec![parse_formula(formula).unwrap()];
            while let Some(expr) = stack.pop() {
                if let Expr::Function { args, .. } = expr {
                    assert_eq!(args.capacity(), args.len(), "{formula}");
                    stack.extend(args);
                }
            }
        }
    }

    #[test]
    fn function_arguments_keep_order_and_exact_capacity_at_every_count() {
        for count in 1..=12_u32 {
            let numbers = (1..=count).map(|n| n.to_string()).collect::<Vec<_>>();
            let formula = format!("F({})", numbers.join(","));
            let Expr::Function { args, .. } = parse_formula(&formula).unwrap() else {
                panic!("{formula}");
            };
            assert_eq!(args.capacity(), args.len(), "{formula}");
            let expected = (1..=count)
                .map(|n| Expr::Number(f64::from(n)))
                .collect::<Vec<_>>();
            assert_eq!(args, expected, "{formula}");

            // `F()` has no arguments; from two upwards, `count - 1` commas
            // give `count` omitted arguments.
            if count < 2 {
                continue;
            }
            let missing = format!("F({})", ",".repeat(count as usize - 1));
            let Expr::Function { args, .. } = parse_formula(&missing).unwrap() else {
                panic!("{missing}");
            };
            assert_eq!(args.capacity(), args.len(), "{missing}");
            assert_eq!(args, vec![Expr::Missing; count as usize], "{missing}");
        }
        let Expr::Function { args, .. } = parse_formula("F(,1,,G(2,,3,4,5),,)").unwrap() else {
            panic!("mixed");
        };
        assert_eq!(args.capacity(), args.len());
        assert_eq!(args.len(), 6);
        assert_eq!(args[1], Expr::Number(1.0));
        let Expr::Function { args: inner, .. } = &args[3] else {
            panic!("inner");
        };
        assert_eq!(inner.capacity(), inner.len());
        assert_eq!(
            inner,
            &vec![
                Expr::Number(2.0),
                Expr::Missing,
                Expr::Number(3.0),
                Expr::Number(4.0),
                Expr::Number(5.0),
            ]
        );
        for index in [0, 2, 4, 5] {
            assert_eq!(args[index], Expr::Missing);
        }
    }

    #[test]
    fn test_parse_boolean_function_no_args() {
        assert_eq!(
            parse_formula("TRUE()").unwrap(),
            Expr::Function {
                name: "TRUE".to_string(),
                args: vec![],
            }
        );
        assert_eq!(
            parse_formula("FALSE()").unwrap(),
            Expr::Function {
                name: "FALSE".to_string(),
                args: vec![],
            }
        );
    }

    #[test]
    fn test_parse_function_one_arg() {
        let result = parse_formula("ABS(-5)").unwrap();
        assert_eq!(
            result,
            Expr::Function {
                name: "ABS".to_string(),
                args: vec![Expr::UnaryOp {
                    op: UnaryOperator::Neg,
                    operand: Box::new(Expr::Number(5.0)),
                }],
            }
        );
    }

    #[test]
    fn test_parse_function_multi_args() {
        let result = parse_formula("SUM(1,2,3)").unwrap();
        assert_eq!(
            result,
            Expr::Function {
                name: "SUM".to_string(),
                args: vec![Expr::Number(1.0), Expr::Number(2.0), Expr::Number(3.0),],
            }
        );
    }

    #[test]
    fn test_parse_omitted_function_args() {
        for (formula, args) in [
            (
                "IF(A1,,1)",
                vec![
                    Expr::CellRef(CellReference {
                        col: "A".to_string(),
                        row: 1,
                        abs_col: false,
                        abs_row: false,
                        sheet: None,
                    }),
                    Expr::Missing,
                    Expr::Number(1.0),
                ],
            ),
            (
                "IF(,1,2)",
                vec![Expr::Missing, Expr::Number(1.0), Expr::Number(2.0)],
            ),
            (
                "IF(A1,1,)",
                vec![
                    Expr::CellRef(CellReference {
                        col: "A".to_string(),
                        row: 1,
                        abs_col: false,
                        abs_row: false,
                        sheet: None,
                    }),
                    Expr::Number(1.0),
                    Expr::Missing,
                ],
            ),
        ] {
            assert_eq!(
                parse_formula(formula).unwrap(),
                Expr::Function {
                    name: "IF".to_string(),
                    args,
                }
            );
        }
    }

    #[test]
    fn test_parse_nested_function() {
        let result = parse_formula("SUM(A1:A10,MAX(B1:B10))").unwrap();
        assert_eq!(
            result,
            Expr::Function {
                name: "SUM".to_string(),
                args: vec![
                    Expr::Range {
                        start: CellReference {
                            col: "A".to_string(),
                            row: 1,
                            abs_col: false,
                            abs_row: false,
                            sheet: None,
                        },
                        end: CellReference {
                            col: "A".to_string(),
                            row: 10,
                            abs_col: false,
                            abs_row: false,
                            sheet: None,
                        },
                    },
                    Expr::Function {
                        name: "MAX".to_string(),
                        args: vec![Expr::Range {
                            start: CellReference {
                                col: "B".to_string(),
                                row: 1,
                                abs_col: false,
                                abs_row: false,
                                sheet: None,
                            },
                            end: CellReference {
                                col: "B".to_string(),
                                row: 10,
                                abs_col: false,
                                abs_row: false,
                                sheet: None,
                            },
                        }],
                    },
                ],
            }
        );
    }

    #[test]
    fn test_parse_equal() {
        let result = parse_formula("A1=B1").unwrap();
        assert_eq!(
            result,
            Expr::BinaryOp {
                op: BinaryOperator::Eq,
                left: Box::new(Expr::CellRef(CellReference {
                    col: "A".to_string(),
                    row: 1,
                    abs_col: false,
                    abs_row: false,
                    sheet: None,
                })),
                right: Box::new(Expr::CellRef(CellReference {
                    col: "B".to_string(),
                    row: 1,
                    abs_col: false,
                    abs_row: false,
                    sheet: None,
                })),
            }
        );
    }

    #[test]
    fn test_parse_not_equal() {
        let result = parse_formula("A1<>B1").unwrap();
        assert_eq!(
            result,
            Expr::BinaryOp {
                op: BinaryOperator::Ne,
                left: Box::new(Expr::CellRef(CellReference {
                    col: "A".to_string(),
                    row: 1,
                    abs_col: false,
                    abs_row: false,
                    sheet: None,
                })),
                right: Box::new(Expr::CellRef(CellReference {
                    col: "B".to_string(),
                    row: 1,
                    abs_col: false,
                    abs_row: false,
                    sheet: None,
                })),
            }
        );
    }

    #[test]
    fn test_parse_less_than() {
        let result = parse_formula("A1<B1").unwrap();
        assert_eq!(
            result,
            Expr::BinaryOp {
                op: BinaryOperator::Lt,
                left: Box::new(Expr::CellRef(CellReference {
                    col: "A".to_string(),
                    row: 1,
                    abs_col: false,
                    abs_row: false,
                    sheet: None,
                })),
                right: Box::new(Expr::CellRef(CellReference {
                    col: "B".to_string(),
                    row: 1,
                    abs_col: false,
                    abs_row: false,
                    sheet: None,
                })),
            }
        );
    }

    #[test]
    fn test_parse_concat() {
        let result = parse_formula("A1&B1").unwrap();
        assert_eq!(
            result,
            Expr::BinaryOp {
                op: BinaryOperator::Concat,
                left: Box::new(Expr::CellRef(CellReference {
                    col: "A".to_string(),
                    row: 1,
                    abs_col: false,
                    abs_row: false,
                    sheet: None,
                })),
                right: Box::new(Expr::CellRef(CellReference {
                    col: "B".to_string(),
                    row: 1,
                    abs_col: false,
                    abs_row: false,
                    sheet: None,
                })),
            }
        );
    }

    #[test]
    fn test_parse_complex_formula() {
        // "SUM(A1:A10)+AVERAGE(B1:B10)*2"
        let result = parse_formula("SUM(A1:A10)+AVERAGE(B1:B10)*2").unwrap();
        assert_eq!(
            result,
            Expr::BinaryOp {
                op: BinaryOperator::Add,
                left: Box::new(Expr::Function {
                    name: "SUM".to_string(),
                    args: vec![Expr::Range {
                        start: CellReference {
                            col: "A".to_string(),
                            row: 1,
                            abs_col: false,
                            abs_row: false,
                            sheet: None,
                        },
                        end: CellReference {
                            col: "A".to_string(),
                            row: 10,
                            abs_col: false,
                            abs_row: false,
                            sheet: None,
                        },
                    }],
                }),
                right: Box::new(Expr::BinaryOp {
                    op: BinaryOperator::Mul,
                    left: Box::new(Expr::Function {
                        name: "AVERAGE".to_string(),
                        args: vec![Expr::Range {
                            start: CellReference {
                                col: "B".to_string(),
                                row: 1,
                                abs_col: false,
                                abs_row: false,
                                sheet: None,
                            },
                            end: CellReference {
                                col: "B".to_string(),
                                row: 10,
                                abs_col: false,
                                abs_row: false,
                                sheet: None,
                            },
                        }],
                    }),
                    right: Box::new(Expr::Number(2.0)),
                }),
            }
        );
    }

    #[test]
    fn test_parse_sheet_ref() {
        let result = parse_formula("Sheet1!A1").unwrap();
        assert_eq!(
            result,
            Expr::CellRef(CellReference {
                col: "A".to_string(),
                row: 1,
                abs_col: false,
                abs_row: false,
                sheet: Some("Sheet1".to_string()),
            })
        );
    }

    fn reference(
        col: &str,
        row: u32,
        abs_col: bool,
        abs_row: bool,
        sheet: Option<&str>,
    ) -> CellReference {
        CellReference {
            col: col.to_string(),
            row,
            abs_col,
            abs_row,
            sheet: sheet.map(str::to_string),
        }
    }

    fn range(start: CellReference, end: CellReference) -> Expr {
        Expr::Range { start, end }
    }

    #[test]
    fn whole_column_and_row_references_parse_as_ranges() {
        let cases = [
            (
                "A:A",
                range(
                    reference("A", 1, false, false, None),
                    reference("A", 1_048_576, false, false, None),
                ),
            ),
            (
                "$A:$C",
                range(
                    reference("A", 1, true, false, None),
                    reference("C", 1_048_576, true, false, None),
                ),
            ),
            (
                "b:a",
                range(
                    reference("B", 1, false, false, None),
                    reference("A", 1_048_576, false, false, None),
                ),
            ),
            (
                "Sheet1!A:B",
                range(
                    reference("A", 1, false, false, Some("Sheet1")),
                    reference("B", 1_048_576, false, false, None),
                ),
            ),
            (
                "'My Sheet'!$B:$B",
                range(
                    reference("B", 1, true, false, Some("My Sheet")),
                    reference("B", 1_048_576, true, false, None),
                ),
            ),
            (
                "A:XFD",
                range(
                    reference("A", 1, false, false, None),
                    reference("XFD", 1_048_576, false, false, None),
                ),
            ),
            (
                "1:1",
                range(
                    reference("A", 1, false, false, None),
                    reference("XFD", 1, false, false, None),
                ),
            ),
            (
                "$2:3",
                range(
                    reference("A", 2, false, true, None),
                    reference("XFD", 3, false, false, None),
                ),
            ),
            (
                "5:2",
                range(
                    reference("A", 5, false, false, None),
                    reference("XFD", 2, false, false, None),
                ),
            ),
            (
                "Sheet1!1:3",
                range(
                    reference("A", 1, false, false, Some("Sheet1")),
                    reference("XFD", 3, false, false, None),
                ),
            ),
            (
                "1:1048576",
                range(
                    reference("A", 1, false, false, None),
                    reference("XFD", 1_048_576, false, false, None),
                ),
            ),
        ];
        for (text, expected) in cases {
            assert_eq!(parse_formula(text).unwrap(), expected, "{text}");
        }
        let sum = parse_formula("SUM(A:A, 1:2)+1").unwrap();
        let Expr::BinaryOp { left, .. } = sum else {
            panic!("expected a binary operation");
        };
        let Expr::Function { args, .. } = *left else {
            panic!("expected a function call");
        };
        assert!(matches!(
            args.as_slice(),
            [Expr::Range { .. }, Expr::Range { .. }]
        ));
    }

    #[test]
    fn malformed_whole_column_and_row_references_stay_errors() {
        for text in [
            "0:0",
            "1048577:1",
            "1:1048577",
            "A:1",
            "1:A",
            "A:B(",
            "1:2A",
            "A:$",
            "A:B!",
            "A:",
            ":A",
            "1:",
        ] {
            assert!(parse_formula(text).is_err(), "{text} should not parse");
        }
    }

    /// `expr` as nested text: `(left op right)`, `<left op right>` for a
    /// reference operator, `[inner]` for parentheses and `{callee}(args)` for a
    /// call of a value. Only for the small formulas of the tests: it recurses.
    fn tree(expr: &Expr) -> String {
        let cell = |cell: &CellReference| {
            let sheet = cell.sheet.as_ref();
            let sheet = sheet.map(|name| format!("{name}!")).unwrap_or_default();
            format!("{sheet}{}{}", cell.col, cell.row)
        };
        let list = |args: &[Expr]| args.iter().map(tree).collect::<Vec<_>>().join(",");
        match expr {
            Expr::Number(number) => number.to_string(),
            Expr::String(text) => format!("{text:?}"),
            Expr::Bool(value) => value.to_string(),
            Expr::Error(text) | Expr::Name(text) => text.clone(),
            Expr::Missing => String::new(),
            Expr::CellRef(reference) => cell(reference),
            Expr::Range { start, end } => format!("{}:{}", cell(start), cell(end)),
            Expr::Function { name, args } => format!("{name}({})", list(args)),
            Expr::BinaryOp { op, left, right } => {
                format!("({} {op:?} {})", tree(left), tree(right))
            }
            Expr::UnaryOp { op, operand } => format!("{op:?}({})", tree(operand)),
            Expr::Paren(inner) => format!("[{}]", tree(inner)),
            Expr::Array(array) => {
                let rows = array.values().chunks(array.columns());
                let rows = rows.map(|row| {
                    let values = row.iter().map(|value| match value {
                        CellValue::Number(number) => number.to_string(),
                        CellValue::String(text) => format!("{text:?}"),
                        CellValue::Bool(value) => value.to_string(),
                        CellValue::Error(code) => code.clone(),
                        other => panic!("{other:?} in an array constant"),
                    });
                    values.collect::<Vec<_>>().join(",")
                });
                format!("{{{}}}", rows.collect::<Vec<_>>().join(";"))
            }
            Expr::ReferenceOp { op, left, right } => {
                let op = match op {
                    ReferenceOperator::Range => ":",
                    ReferenceOperator::Intersection => "&",
                    ReferenceOperator::Union => ",",
                };
                format!("<{} {op} {}>", tree(left), tree(right))
            }
            Expr::Call { callee, args } => format!("{{{}}}({})", tree(callee), list(args)),
            Expr::TableRef(table) => {
                let columns = table.columns.as_ref();
                let columns = columns.map(|(first, last)| format!(" {first}..{last}"));
                format!(
                    "{}[{:?}{}]",
                    table.table.as_deref().unwrap_or_default(),
                    table.rows,
                    columns.unwrap_or_default()
                )
            }
            Expr::NameValue(formula) => format!("name({})", tree(formula)),
            Expr::SheetSpan(span) => {
                let cells = Expr::Range {
                    start: span.start.clone(),
                    end: span.end.clone(),
                };
                format!("{}..{}!{}", span.first, span.last, tree(&cells))
            }
        }
    }

    fn assert_trees(cases: &[(&str, &str)]) {
        for (text, expected) in cases {
            let expr = parse_formula(text).unwrap_or_else(|error| panic!("{text}: {error}"));
            assert_eq!(tree(&expr), *expected, "{text}");
            assert_eq!(expr.structural_metrics(), reference_metrics(&expr, 1, 0));
            assert_primary_dispatch_matches(text);
            expr.release();
        }
    }

    #[test]
    fn array_constants_hold_what_excel_accepts() {
        assert_trees(&[
            ("{1,2;3,4}", "{1,2;3,4}"),
            ("{1;2}", "{1;2}"),
            ("{+1,-2}", "{1,-2}"),
            ("{-1.5E-3,.5,1.0}", "{-0.0015,0.5,1}"),
            ("{ 1 , 2 ;\t3 ,\n4 }", "{1,2;3,4}"),
            ("{\"a\"\"b\",\"\",\"};{\"}", "{\"a\\\"b\",\"\",\"};{\"}"),
            ("{TRUE,false}", "{true,false}"),
            (
                "{#DIV/0!,#NULL!,#NAME?,#NUM!,#REF!,#VALUE!,#n/a}",
                "{#DIV/0!,#NULL!,#NAME?,#NUM!,#REF!,#VALUE!,#N/A}",
            ),
            ("-{1,2}*{3}%", "(Neg({1,2}) Mul Percent({3}))"),
            ("SUM({1,2},{3})", "SUM({1,2},{3})"),
            ("{1.4999999999999998}", "{1.49999999999999}"),
        ]);
        let Expr::Array(array) = parse_formula("{1,2,3;4,5,6}").unwrap() else {
            panic!("not an array constant");
        };
        assert_eq!((array.rows(), array.columns()), (2, 3));
        for refused in [
            "{}",
            "{1,2;3}",
            "{1;2,3}",
            "{A1}",
            "{1+1}",
            "{1%}",
            "{{1}}",
            "{1,}",
            "{,1}",
            "{1;}",
            "{--1}",
            "{- 1}",
            "{-\"a\"}",
            "{+TRUE}",
            "{-TRUE}",
            "{-#N/A}",
            "{(1)}",
            "{1 2}",
            "{Rate}",
            "{PI()}",
            "{#SPILL!}",
            "{#CALC!}",
            "{1",
            "{",
            "1}",
            "{\"a}",
            "{1}(1)",
            "{1} {2}",
            "A1:{1}",
            "{1}#",
        ] {
            assert!(parse_formula(refused).is_err(), "{refused}");
            assert_primary_dispatch_matches(refused);
        }
    }

    /// The trees follow from the results that Excel stores for these formulas.
    #[test]
    fn reference_operators_bind_as_in_excel() {
        assert_trees(&[
            // The range binds tightest. Two cells and the colon between them
            // are one node wherever they stand, which gives the same range.
            ("A1:INDEX(B:B,3)", "<A1 : INDEX(B1:B1048576,3)>"),
            ("INDEX(A:A,1):C3", "<INDEX(A1:A1048576,1) : C3>"),
            (
                "INDEX(A:A,1):INDEX(A:A,2)",
                "<INDEX(A1:A1048576,1) : INDEX(A1:A1048576,2)>",
            ),
            ("OFFSET(D!A1,1,0):'D'!A3", "<OFFSET(D!A1,1,0) : D!A3>"),
            ("A1:B2:C3", "<A1:B2 : C3>"),
            ("A1:B2:C3:D4", "<A1:B2 : C3:D4>"),
            ("A:A:B:B", "<A1:A1048576 : B1:B1048576>"),
            ("A1 : B2", "A1:B2"),
            ("D!A1 :B2: C3", "<D!A1:B2 : C3>"),
            ("A : C", "<A : C>"),
            ("A1:(B2)", "<A1 : [B2]>"),
            ("(A1):B2", "<[A1] : B2>"),
            ("#REF!:A3", "<#REF! : A3>"),
            ("A1:#REF!", "<A1 : #REF!>"),
            ("Rate:'D'!B3", "<Rate : D!B3>"),
            ("Jan:'Mar'!A1", "<Jan : Mar!A1>"),
            ("Rate:Three", "<Rate : Three>"),
            ("A1:Three", "<A1 : Three>"),
            ("Jan!Loc:B3", "<Jan!Loc : B3>"),
            ("A1:Data!B2", "A1:Data!B2"),
            // Then the intersection, and the union outside arguments.
            ("A1:C3 B2:D4", "<A1:C3 & B2:D4>"),
            ("A1:C1 A3:C3  B:B", "<<A1:C1 & A3:C3> & B1:B1048576>"),
            (
                "A1:C3 B2:INDEX(D:D,4)",
                "<A1:C3 & <B2 : INDEX(D1:D1048576,4)>>",
            ),
            ("A1:B2 (B2:C3)", "<A1:B2 & [B2:C3]>"),
            ("B2 (A1:C3)", "<B2 & [A1:C3]>"),
            ("Three (RowTwo)", "<Three & [RowTwo]>"),
            ("Rate RowTwo", "<Rate & RowTwo>"),
            ("1:1 A:A", "<A1:XFD1 & A1:A1048576>"),
            ("(A1:A2,C1:C2)", "[<A1:A2 , C1:C2>]"),
            ("(A1,B1,C1)", "[<<A1 , B1> , C1>]"),
            ("((A1,B1),C1)", "[<[<A1 , B1>] , C1>]"),
            ("(A1:B2 B2:C3,A1)", "[<<A1:B2 & B2:C3> , A1>]"),
            ("(A1 , B1)", "[<A1 , B1>]"),
            ("A1,B1", "<A1 , B1>"),
            ("SUM(A1:A2,C1:C2 C1:C3)", "SUM(A1:A2,<C1:C2 & C1:C3>)"),
            ("SUM((A1,B1),C1)", "SUM([<A1 , B1>],C1)"),
            ("SUM((A1,IF(B1,C1,D1)))", "SUM([<A1 , IF(B1,C1,D1)>])"),
            ("(A1,B1) A1:C1", "<[<A1 , B1>] & A1:C1>"),
            // Other operators bind less tightly.
            ("-A1:A3 A2:C2", "Neg(<A1:A3 & A2:C2>)"),
            ("A1:A3 A2:C2^2", "(<A1:A3 & A2:C2> Pow 2)"),
            ("A1:A3 A2:C2%", "Percent(<A1:A3 & A2:C2>)"),
            ("(-A1,B1)", "[Neg(<A1 , B1>)]"),
            ("1+A1 B1*2", "(1 Add (<A1 & B1> Mul 2))"),
            ("A1 -B1", "(A1 Sub B1)"),
            ("A1 +B1 = C1 & D1", "((A1 Add B1) Eq (C1 Concat D1))"),
            ("SUM (A1)+LOG10 (A1)", "(SUM(A1) Add LOG10(A1))"),
        ]);
    }

    #[test]
    fn calls_and_stored_operators_have_trees() {
        assert_trees(&[
            (
                "_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(2)",
                "{_XLFN.LAMBDA(_xlpm.x,(_xlpm.x Add 1))}(2)",
            ),
            ("Name(2)", "NAME(2)"),
            ("\u{c774}\u{b984}(2)", "\u{c774}\u{b984}(2)"),
            ("Name(1)(2)( 3 , 4)", "{{NAME(1)}(2)}(3,4)"),
            ("Name(1)()", "{NAME(1)}()"),
            ("Name(1)(,2)", "{NAME(1)}(,2)"),
            ("(Name)(4)", "{[Name]}(4)"),
            ("Jan!Name(2)", "{Jan!Name}(2)"),
            ("D!A1(2)", "{D!A1}(2)"),
            ("(A1)(2)", "{[A1]}(2)"),
            ("F(1)(A1:B2) C1", "<{F(1)}(A1:B2) & C1>"),
            ("F(G(1)(2)+1)(3)*2", "({F(({G(1)}(2) Add 1))}(3) Mul 2)"),
            ("_xlpm.f(3)", "_XLPM.F(3)"),
            ("@A1:A3", "_XLFN.SINGLE(A1:A3)"),
            ("_xlfn.SINGLE(A1:A3)", "_XLFN.SINGLE(A1:A3)"),
            (
                "-@A1:A3 B1%^2",
                "(Neg(Percent(_XLFN.SINGLE(<A1:A3 & B1>))) Pow 2)",
            ),
            (
                "@ Rate+@INDEX(A:A,1)",
                "(_XLFN.SINGLE(Rate) Add _XLFN.SINGLE(INDEX(A1:A1048576,1)))",
            ),
            ("A1#", "_XLFN.ANCHORARRAY(A1)"),
            ("_xlfn.ANCHORARRAY(A1)", "_XLFN.ANCHORARRAY(A1)"),
            ("SUM(D!$A$1#,1)", "SUM(_XLFN.ANCHORARRAY(D!A1),1)"),
            (
                "A1#:B2# C1",
                "<<_XLFN.ANCHORARRAY(A1) : _XLFN.ANCHORARRAY(B2)> & C1>",
            ),
            ("#REF!#", "_XLFN.ANCHORARRAY(#REF!)"),
        ]);
    }

    #[test]
    fn text_that_is_no_reference_joins_no_operator() {
        for refused in [
            "1 2",
            "\"a\" A1",
            "A1 \"a\"",
            "TRUE A1",
            "A1:1",
            "1:A1",
            "A1:\"a\"",
            "A1:-A3",
            "A1:TRUE",
            "A1::A3",
            "A1:",
            "A1 :",
            "A1##",
            "1#",
            "A1:B2(2)",
            "1(2)",
            "\"a\"(2)",
            "(1,2)",
            "(A1+1,B1)",
            "(A1,B1+)",
            "(A1,-B1)",
            "(A1%,B1)",
            "(A1,)",
            "(,A1)",
            "A1,",
            ",A1",
            "SUM((A1,B1)",
            "F(1)(",
            "F(1)(2",
            "F(1) (2)",
            "Name (4)",
            "@",
            // Cells of other workbooks have no tree.
            "'Jan':Mar!A1",
            "'Jan':'Mar'!A1",
            // Excel stores this as a reference to the workbook 1.
            "1:D!A1",
            "[1]Sheet1!A1",
            "[Book1.xlsx]Sheet1!A1",
            "Jan:Mar!D!A1",
            "Jan:Mar!Rate",
            "Jan:Mar!A1:D!B2",
            "Sales[",
            "Sales[Qty",
            "Sales[Qty]]",
            "Sales[[Qty]",
            "Sales[[Qty],[Price]]",
            "Sales[[Qty],[#Data]]",
            "Sales[#Nope]",
            "Sales[[#Headers],[#Totals]]",
            "Sales[[#This Row],[#Data]]",
            "Sales[[#Data],]",
            "Sales[a[b]]",
            "Sales[Qty][Qty]",
            "Sales[Qty]x",
            "Sales[']",
            "D!Sales[Qty]",
            "[]!Rate",
            "[0]!2",
            "[0]!Sales[Qty]",
            "[1]!Rate",
            "[1]!Name(2)",
            "[1]!Sales[Qty]",
            "[Book.xlsx]!Rate",
            "IFERROR([1]!Rate,1)",
            "'[1]D'!Rate",
            "'[1]D'!Name(2)",
            "'[Book.xlsx]D'!#REF!",
        ] {
            assert!(parse_formula(refused).is_err(), "{refused}");
            assert_primary_dispatch_matches(refused);
        }
    }

    #[test]
    fn sheet_spans_and_structured_references_have_trees() {
        assert_trees(&[
            ("Jan:Mar!A1", "Jan..Mar!A1:A1"),
            ("SUM(Jan:Mar!A1:$B2,1)", "SUM(Jan..Mar!A1:B2,1)"),
            ("'Jan:My Sheet'!A1:B2", "Jan..My Sheet!A1:B2"),
            ("'It''s:Q1'!A:A", "It's..Q1!A1:A1048576"),
            ("Jan:Mar!2:3", "Jan..Mar!A2:XFD3"),
            ("Rate:D!B3", "Rate..D!B3:B3"),
            // The sheets of another workbook.
            ("'[1]Jan:Mar'!A1", "[1]Jan:Mar!A1"),
            ("Sales[]", "Sales[Data]"),
            ("Sales[Qty]*2", "(Sales[Data Qty..Qty] Mul 2)"),
            ("[Qty]", "[Data Qty..Qty]"),
            (
                "[@Qty]+[@[A b]]",
                "([ThisRow Qty..Qty] Add [ThisRow A b..A b])",
            ),
            ("Sales[@]", "Sales[ThisRow]"),
            ("Sales[@[Qty]:[Price]]", "Sales[ThisRow Qty..Price]"),
            ("Sales[#all]", "Sales[All]"),
            ("Sales[[#This Row],[Qty]]", "Sales[ThisRow Qty..Qty]"),
            (
                "Sales[ [#Headers] , [#Data] , [Qty] : [Price] ]",
                "Sales[HeadersAndData Qty..Price]",
            ),
            ("Sales[[#Data],[#Totals]]", "Sales[DataAndTotals]"),
            (
                "SUM(T1.x[a'[b']'#''\"+(,c])",
                "SUM(T1.x[Data a[b]#'\"+(,c..a[b]#'\"+(,c])",
            ),
            ("A1:Sales[Qty]", "<A1 : Sales[Data Qty..Qty]>"),
            ("Sales[Qty] A2:C2", "<Sales[Data Qty..Qty] & A2:C2>"),
            ("[0]!Rate*2", "([0]!Rate Mul 2)"),
            ("[0]!Name(2)", "{[0]!Name}(2)"),
            ("\\a?b.c+x\\y", "(\\a?b.c Add x\\y)"),
            (
                "#REF!$A$1+#REF!B2:C3+#REF!Rate",
                "((#REF! Add #REF!) Add #REF!)",
            ),
            ("SUM(#REF!A:B,#REF!)", "SUM(#REF!,#REF!)"),
        ]);
    }

    #[test]
    fn limits_cover_every_construct_on_a_small_stack() {
        let stack_kib = if cfg!(debug_assertions) { 256 } else { 64 };
        on_small_stack(stack_kib, || {
            let dimension = |formula: &str| {
                let error = parse_formula(formula).map(Expr::release).unwrap_err();
                error.resource_metadata().map(|data| data.dimension_code())
            };
            let join = |unit: &str, by: &str, count: usize| vec![unit; count].join(by);
            for by in [":", " ", ",", " : "] {
                // A colon between two cells makes one node of them.
                let unit = "F()";
                assert!(parse_formula(&join(unit, by, 513)).is_ok(), "{by:?}");
                let over = join(unit, by, 514);
                assert_eq!(dimension(&over), Some("nesting_depth"), "{by:?}");
                // As many as the tokens allow.
                assert_eq!(dimension(&join("A1", by, 6_000)), Some("nesting_depth"));
            }
            for (first, repeated, last) in [
                ("F", "()", ""),
                ("F", "(1)", ""),
                ("", "@", "A1"),
                ("", "-@", "A1"),
                ("", "(", "A1"),
                ("", "F(1)(", ""),
            ] {
                let formula = format!("{first}{}{last}", repeated.repeat(4_000));
                assert_eq!(dimension(&formula), Some("nesting_depth"), "{repeated}");
            }
            let nested = |depth: usize| {
                let mut formula = "A1".to_string();
                for _ in 0..depth {
                    formula = format!("({formula})#");
                }
                formula
            };
            assert!(parse_formula(&nested(31)).is_ok());
            assert_eq!(dimension(&nested(32)), Some("nesting_depth"));

            // An array constant takes a token for every value and separator,
            // and a node for every value.
            for by in [",", ";"] {
                for unit in ["1", "\"\"", "-1", "#N/A", "TRUE"] {
                    let array = |count| format!("{{{}}}", join(unit, by, count));
                    assert!(parse_formula(&array(5_000)).is_ok(), "{unit}{by}");
                }
                for unit in ["1", "\"\""] {
                    let array = |count| format!("{{{}}}", join(unit, by, count));
                    assert!(parse_formula(&array(8_191)).is_ok(), "{unit}{by}");
                    assert_eq!(dimension(&array(8_192)), Some("token_count"));
                }
            }
            let limits = FormulaLimits {
                per_formula_ast_nodes: 4,
                ..FormulaLimits::secure_default()
            };
            let budget = FormulaBudget::for_parse(limits).unwrap();
            assert!(parse_formula_with_budget("{1,2,3}", &budget).is_ok());
            let error = parse_formula_with_budget("{1,2,3,4}", &budget).unwrap_err();
            let metadata = error.resource_metadata().unwrap();
            assert_eq!(metadata.dimension_code(), "node_count");
            assert_eq!((metadata.limit(), metadata.observed()), (4, 5));
        });
    }

    /// A failing call must not make the parser read its arguments again, which
    /// would double the time with every level of nesting.
    #[test]
    fn failing_nested_calls_are_read_once() {
        for opening in [
            "F(", "LOG10 (", "B2 (", "S!F(", "F(1)(", "A1:F(", "(A1,", "SUM ((", "@F(",
        ] {
            let formula = opening.repeat(30);
            let started = std::time::Instant::now();
            assert!(parse_formula(&formula).is_err(), "{opening}");
            assert!(
                parse_formula(&format!("{formula}1 1")).is_err(),
                "{opening}"
            );
            assert!(started.elapsed().as_secs() < 5, "{opening}");
        }
    }
}
