use std::borrow::Cow;
use std::ops::Range;

use crate::error::{Error, Result};
use crate::formula::functions::resolve_function;
use crate::utils::cell_ref::{
    column_number_to_name, is_unquoted_sheet_name_char, reference_column, reference_row,
};
use crate::utils::constants::{MAX_COLUMNS, MAX_ROWS};

#[derive(Debug, Clone, Copy)]
struct ParsedCellRef {
    end: usize,
    abs_col: bool,
    abs_row: bool,
    col: u32,
    row: u32,
}

/// One endpoint of a reference. A missing coordinate marks a whole-row or
/// whole-column endpoint, such as `A` in `A:C` or `3` in `3:5`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct RefEndpoint {
    pub(crate) col: Option<u32>,
    pub(crate) row: Option<u32>,
    pub(crate) abs_col: bool,
    pub(crate) abs_row: bool,
}

/// A single cell, a cell range, or a whole-row/column range.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct RefArea {
    pub(crate) start: RefEndpoint,
    pub(crate) end: Option<RefEndpoint>,
}

/// How one reference token is rewritten.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum RefEdit {
    /// Emit the original token text unchanged.
    Keep,
    /// Emit the given area.
    Replace(RefArea),
    /// The referenced cells were deleted or pushed off the grid; emit `#REF!`.
    Delete,
}

/// A row or column insertion/removal applied to one worksheet.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum StructuralShift {
    InsertRows { start: u32, count: u32 },
    RemoveRows { start: u32, count: u32 },
    InsertCols { start: u32, count: u32 },
    RemoveCols { start: u32, count: u32 },
}

impl StructuralShift {
    /// Returns `(is_row_axis, is_removal, start, count)`.
    fn parts(self) -> (bool, bool, u32, u32) {
        match self {
            Self::InsertRows { start, count } => (true, false, start, count),
            Self::RemoveRows { start, count } => (true, true, start, count),
            Self::InsertCols { start, count } => (false, false, start, count),
            Self::RemoveCols { start, count } => (false, true, start, count),
        }
    }

    /// Whether the edit removes rows or columns.
    pub(crate) fn is_removal(self) -> bool {
        self.parts().1
    }

    /// Whether the edit moves rows (as opposed to columns).
    pub(crate) fn is_row_axis(self) -> bool {
        self.parts().0
    }

    /// Shift one coordinate on the edited axis. Returns `None` when the
    /// coordinate lies inside a removed band.
    pub(crate) fn shift_index(self, value: u32) -> Option<u32> {
        let (_, remove, start, count) = self.parts();
        if value < start {
            return Some(value);
        }
        if !remove {
            return Some(value.saturating_add(count));
        }
        let last_removed = start.saturating_add(count.saturating_sub(1));
        if value <= last_removed {
            None
        } else {
            Some(value - count)
        }
    }

    /// Shift a position that must survive the edit, such as a drawing anchor
    /// or a selection. Positions inside a removed band collapse onto the first
    /// row or column that follows the band.
    pub(crate) fn shift_point(self, col: u32, row: u32) -> (u32, u32) {
        let (rows, _, start, _) = self.parts();
        let map = |value: u32| self.shift_index(value).unwrap_or(start);
        if rows {
            (col, map(row))
        } else {
            (map(col), row)
        }
    }

    /// Shift an inclusive span on the edited axis. A span that partially
    /// overlaps a removed band shrinks; a span fully inside it is removed.
    fn shift_span(self, lo: u32, hi: u32) -> Option<(u32, u32)> {
        let (_, _, start, _) = self.parts();
        match (self.shift_index(lo), self.shift_index(hi)) {
            (Some(lo), Some(hi)) => Some((lo, hi)),
            (None, Some(hi)) => Some((start, hi)),
            // `lo` survived below the band, so `start` is at least 2.
            (Some(lo), None) => Some((lo, start - 1)),
            (None, None) => None,
        }
    }

    /// Last row or column of the grid on the edited axis.
    fn axis_max(self) -> u32 {
        if self.is_row_axis() {
            MAX_ROWS
        } else {
            MAX_COLUMNS
        }
    }

    /// The error for an insertion that moves content to the row or column
    /// `index`, which is outside the grid.
    fn off_grid_error(self, index: u32) -> Error {
        if self.is_row_axis() {
            Error::InvalidRowNumber(index)
        } else {
            Error::InvalidColumnNumber(index)
        }
    }

    /// The error for an insertion that pushes what is in the last row or column
    /// off the grid.
    pub(crate) fn edge_error(self) -> Error {
        self.off_grid_error(self.shift_index(self.axis_max()).unwrap_or(0))
    }

    /// [`Self::apply`] for the address of stored content, of which an insertion
    /// must not push any part off the grid. Only a range that ends on the last
    /// row or column already may lose its end: it stays there.
    ///
    /// The error names the row or column where the content would have started,
    /// or, when that is on the grid, where it would have ended.
    fn apply_to_content(self, area: &RefArea) -> Result<RefEdit> {
        let index = |endpoint: &RefEndpoint| match self.is_row_axis() {
            true => endpoint.row,
            false => endpoint.col,
        };
        let ends = [area.end.as_ref().unwrap_or(&area.start), &area.start].map(index);
        if let (false, [Some(one), Some(other)]) = (self.is_removal(), ends) {
            let max = self.axis_max();
            let (first, last) = (one.min(other), one.max(other));
            for (old, is_pinned) in [(first, false), (last, last == max)] {
                let new = self.shift_index(old).unwrap_or(old);
                if new > max && !is_pinned {
                    return Err(self.off_grid_error(new));
                }
            }
        }
        Ok(self.apply(area))
    }

    /// Apply the edit to a parsed reference area. The end of a range that
    /// would pass the last row or column stays pinned to it, so `A2:A1048576`
    /// and `A:XFD` keep reaching the edge. A cell, or a range whose first row
    /// or column leaves the grid, is deleted.
    pub(crate) fn apply(self, area: &RefArea) -> RefEdit {
        let rows = self.is_row_axis();
        let max = self.axis_max();
        let get = |endpoint: &RefEndpoint| if rows { endpoint.row } else { endpoint.col };
        let set = |endpoint: &mut RefEndpoint, value: u32| {
            if rows {
                endpoint.row = Some(value);
            } else {
                endpoint.col = Some(value);
            }
        };
        let Some(end) = area.end else {
            return match get(&area.start) {
                None => RefEdit::Replace(*area),
                Some(value) => match self.shift_index(value) {
                    Some(shifted) if shifted <= max => {
                        let mut shifted_area = *area;
                        set(&mut shifted_area.start, shifted);
                        RefEdit::Replace(shifted_area)
                    }
                    _ => RefEdit::Delete,
                },
            };
        };
        match (get(&area.start), get(&end)) {
            (Some(first), Some(second)) => {
                let (lo, hi) = match self.shift_span(first.min(second), first.max(second)) {
                    Some((lo, hi)) if lo <= max => (lo, hi.min(max)),
                    _ => return RefEdit::Delete,
                };
                let mut shifted_area = *area;
                let mut shifted_end = end;
                if first <= second {
                    set(&mut shifted_area.start, lo);
                    set(&mut shifted_end, hi);
                } else {
                    set(&mut shifted_area.start, hi);
                    set(&mut shifted_end, lo);
                }
                shifted_area.end = Some(shifted_end);
                RefEdit::Replace(shifted_area)
            }
            (None, None) => RefEdit::Replace(*area),
            _ => RefEdit::Keep,
        }
    }
}

/// A reference in a formula.
#[derive(Debug)]
struct ParsedReference<'t> {
    parsed: ParsedArea,
    scope: RefScope<'t>,
}

/// The sheets that a reference points into.
#[derive(Debug)]
enum RefScope<'t> {
    /// The sheet of the formula: the reference names none.
    Local,
    /// The sheet of this name, without quotes and escapes. The name of a sheet
    /// of another workbook includes the workbook.
    Sheet(Cow<'t, str>),
    /// Several sheets, as in `Jan:Dec!A1`, or an unknown one, as in `#REF!A1`.
    /// A quoted workbook path with a drive letter counts as this too.
    Sheets,
}

impl RefScope<'_> {
    /// Whether this is the sheet of the formula and `local` is true, or a
    /// single sheet whose name `is_selected` accepts.
    fn selects(&self, local: bool, is_selected: impl Fn(&str) -> bool) -> bool {
        match self {
            RefScope::Local => local,
            RefScope::Sheet(name) => is_selected(name),
            RefScope::Sheets => false,
        }
    }
}

/// An area and its place in a text.
#[derive(Debug)]
struct ParsedArea {
    area: RefArea,
    range: Range<usize>,
    /// The colon between the two ends with the space around it; empty for a
    /// cell.
    joint: Range<usize>,
}

/// Whether `ch` continues a word: a name of a function, sheet, table or
/// defined name, a number, or the letters and digits of a reference. What
/// looks like a reference inside a word is a part of the word. Defined names
/// may contain `\\` and `?`, and of the characters outside ASCII only spaces
/// have a meaning of their own in a formula.
fn is_word_char(ch: char) -> bool {
    if ch.is_ascii() {
        is_unquoted_sheet_name_char(ch) || matches!(ch, '\\' | '?')
    } else {
        !ch.is_whitespace()
    }
}

/// The end of the run of word characters at `at`.
fn word_end(text: &str, at: usize) -> usize {
    text.len() - text[at..].trim_start_matches(is_word_char).len()
}

/// The end of the run of word characters and dollar signs at `at`.
fn operand_end(text: &str, at: usize) -> usize {
    let rest = text[at..].trim_start_matches(|ch| ch == '$' || is_word_char(ch));
    text.len() - rest.len()
}

/// The first position at or after `at` that holds no space or line break.
fn skip_space(text: &str, at: usize) -> usize {
    let bytes = &text.as_bytes()[at..];
    at + bytes.iter().take_while(|b| b.is_ascii_whitespace()).count()
}

/// Whether a reference may end at `end`: no word, table column, call or sheet
/// name goes on there. `LOG10(` is a call, and in `A1:B2!C3` the word `B2` is a
/// sheet. A space before `(` is an intersection, as in `A1:B2 (B1:C3)`.
fn is_ref_end(text: &str, end: usize) -> bool {
    let next = text[end..].chars().next();
    !next.is_some_and(|ch| matches!(ch, '$' | '[' | '(') || is_word_char(ch))
        && text.as_bytes().get(skip_space(text, end)) != Some(&b'!')
}

/// Whether `word`, a cell that ends at `end`, is the function of a call with a
/// space before its arguments: `LOG10 (A1)`.
fn is_spaced_call(text: &str, word: &str, end: usize) -> bool {
    text.as_bytes().get(skip_space(text, end)) == Some(&b'(')
        && resolve_function(&word.to_ascii_uppercase()).is_some()
}

/// Parse a cell at `start`, which no word character precedes.
fn parse_cell_ref_at(s: &str, start: usize) -> Option<ParsedCellRef> {
    let bytes = s.as_bytes();
    let run = |from: usize, is_part: fn(&u8) -> bool| {
        from + bytes[from..].iter().take_while(|b| is_part(b)).count()
    };
    let abs_col = bytes.get(start) == Some(&b'$');
    let col_start = start + usize::from(abs_col);
    let col_end = run(col_start, u8::is_ascii_alphabetic);
    let abs_row = bytes.get(col_end) == Some(&b'$');
    let row_start = col_end + usize::from(abs_row);
    let end = run(row_start, u8::is_ascii_digit);
    if col_end == col_start
        || end == row_start
        || !is_ref_end(s, end)
        || is_spaced_call(s, &s[start..end], end)
    {
        return None;
    }
    Some(ParsedCellRef {
        end,
        abs_col,
        abs_row,
        col: reference_column(&s[col_start..col_end])?,
        row: reference_row(&s[row_start..end])?,
    })
}

fn cell_endpoint(cell: &ParsedCellRef) -> RefEndpoint {
    RefEndpoint {
        col: Some(cell.col),
        row: Some(cell.row),
        abs_col: cell.abs_col,
        abs_row: cell.abs_row,
    }
}

/// Parse `$?LETTERS` (one to three letters) as a whole-column endpoint.
fn parse_col_endpoint_at(s: &str, start: usize) -> Option<(usize, RefEndpoint)> {
    let bytes = s.as_bytes();
    let mut i = start;
    let abs_col = bytes.get(i) == Some(&b'$');
    if abs_col {
        i += 1;
    }
    let col_start = i;
    while i < bytes.len() && bytes[i].is_ascii_alphabetic() {
        i += 1;
    }
    let col = reference_column(&s[col_start..i])?;
    Some((
        i,
        RefEndpoint {
            col: Some(col),
            row: None,
            abs_col,
            abs_row: false,
        },
    ))
}

/// Parse `$?DIGITS` as a whole-row endpoint.
fn parse_row_endpoint_at(s: &str, start: usize) -> Option<(usize, RefEndpoint)> {
    let bytes = s.as_bytes();
    let mut i = start;
    let abs_row = bytes.get(i) == Some(&b'$');
    if abs_row {
        i += 1;
    }
    let row_start = i;
    while i < bytes.len() && bytes[i].is_ascii_digit() {
        i += 1;
    }
    let row = reference_row(&s[row_start..i])?;
    Some((
        i,
        RefEndpoint {
            col: None,
            row: Some(row),
            abs_col: false,
            abs_row,
        },
    ))
}

type EndpointParser = fn(&str, usize) -> Option<(usize, RefEndpoint)>;

/// The colon that joins the end of a range before `at` to the next one, with the
/// space around it.
fn joint_at(s: &str, at: usize) -> Option<Range<usize>> {
    let colon = skip_space(s, at);
    (s.as_bytes().get(colon) == Some(&b':')).then(|| at..skip_space(s, colon + 1))
}

/// Parse a whole-row (`1:3`) or whole-column (`A:C`) range at `start`.
/// `A : C`, with spaces, joins two names.
fn parse_line_range_at(s: &str, start: usize) -> Option<ParsedArea> {
    let parsers: [EndpointParser; 2] = [parse_col_endpoint_at, parse_row_endpoint_at];
    parsers.into_iter().find_map(|parse| {
        let (first_end, first) = parse(s, start)?;
        s[first_end..].strip_prefix(':')?;
        let joint = first_end..first_end + 1;
        let (end, second) = parse(s, joint.end)?;
        is_ref_end(s, end).then_some(ParsedArea {
            area: RefArea {
                start: first,
                end: Some(second),
            },
            range: start..end,
            joint,
        })
    })
}

/// Parse a cell, cell range, or whole-row/column range at `start`, which no word
/// character precedes.
fn parse_area_at(s: &str, start: usize) -> Option<ParsedArea> {
    let Some(first) = parse_cell_ref_at(s, start) else {
        return parse_line_range_at(s, start);
    };
    let second =
        joint_at(s, first.end).and_then(|joint| Some((parse_cell_ref_at(s, joint.end)?, joint)));
    let (end, second, joint) = match second {
        Some((second, joint)) => (second.end, Some(cell_endpoint(&second)), joint),
        None => (first.end, None, first.end..first.end),
    };
    Some(ParsedArea {
        area: RefArea {
            start: cell_endpoint(&first),
            end: second,
        },
        range: start..end,
        joint,
    })
}

/// A sheet name, or a word that may be one.
struct Name<'t> {
    text: Cow<'t, str>,
    end: usize,
    is_quoted: bool,
}

/// The quoted name or the word at `at`, which may be empty; `None` for a quoted
/// name without an end.
fn name_at(text: &str, at: usize) -> Option<Name<'_>> {
    if !text[at..].starts_with('\'') {
        let end = word_end(text, at);
        return Some(Name {
            text: Cow::Borrowed(&text[at..end]),
            end,
            is_quoted: false,
        });
    }
    let start = at + 1;
    let mut close = start;
    let mut is_escaped = false;
    loop {
        close += text[close..].find('\'')?;
        // A doubled apostrophe stands for one in the name.
        if text.as_bytes().get(close + 1) != Some(&b'\'') {
            break;
        }
        is_escaped = true;
        close += 2;
    }
    let content = &text[start..close];
    Some(Name {
        text: match is_escaped {
            true => Cow::Owned(content.replace("''", "'")),
            false => Cow::Borrowed(content),
        },
        end: close + 1,
        is_quoted: true,
    })
}

/// The start of what the sheet name before `name_end` qualifies: the text behind
/// the exclamation mark. `None` when none follows the name.
fn qualified_at(text: &str, name_end: usize) -> Option<usize> {
    let mark = skip_space(text, name_end);
    (text.as_bytes().get(mark) == Some(&b'!')).then(|| skip_space(text, mark + 1))
}

/// Whether an unquoted word reads as a cell or starts with a digit. Excel quotes
/// such sheet names, so `A1:Data!B2` is a range and not a 3-D reference.
fn reads_as_cell(word: &str) -> bool {
    word.starts_with(|ch: char| ch.is_ascii_digit())
        || parse_cell_ref_at(word, 0).is_some_and(|cell| cell.end == word.len())
}

/// The end of the bracket at `at` of a structured reference or a workbook name.
/// Brackets nest, and an apostrophe escapes the next character.
fn nested_bracket_end(text: &str, at: usize) -> Option<usize> {
    let mut depth = 0usize;
    let mut bytes = text.as_bytes()[at..].iter().enumerate();
    while let Some((offset, byte)) = bytes.next() {
        match byte {
            b'\'' => {
                bytes.next();
            }
            b'[' => depth += 1,
            b']' => {
                depth -= 1;
                if depth == 0 {
                    return Some(at + offset + 1);
                }
            }
            _ => {}
        }
    }
    None
}

/// The end of the error literal at `at`, or of the `#` alone, which refers to a
/// spilled range.
fn error_literal_end(text: &str, at: usize) -> usize {
    for literal in ["#DIV/0!", "#N/A"] {
        let end = at + literal.len();
        let found = text.get(at..end);
        if found.is_some_and(|found| found.eq_ignore_ascii_case(literal)) {
            return end;
        }
    }
    let end = word_end(text, at + 1);
    let has_mark = end > at + 1 && text[end..].starts_with('!');
    end + usize::from(has_mark)
}

/// One step of a scan over a formula.
enum Token<'t> {
    /// Text without a reference up to this position.
    Other(usize),
    Reference(ParsedReference<'t>),
}

/// Splits a formula into references and other text from left to right.
///
/// Each token is whole: a string, a quoted name, a bracket or a word is passed
/// over with all that it holds, whatever follows it, so nothing inside is taken
/// for a reference. A string or a quoted name without an end reaches to the end
/// of the text. The scan is linear in the length of the text.
struct Scanner<'t> {
    text: &'t str,
    /// The last closing bracket (0 for none), once an opening one was found
    /// that has no counterpart. From then on a bracket ends at the next closing
    /// one.
    unbalanced: Option<usize>,
}

impl<'t> Scanner<'t> {
    fn new(text: &'t str) -> Self {
        Self {
            text,
            unbalanced: None,
        }
    }

    /// The token at `at`, which must be the start of the text or the end of the
    /// token before it.
    fn token_at(&mut self, at: usize) -> Token<'t> {
        let text = self.text;
        let ch = text[at..].chars().next().unwrap_or(' ');
        match ch {
            '"' => Token::Other(end_of_string_literal(text, at)),
            '#' => {
                let end = error_literal_end(text, at);
                match text[at..end].ends_with('!') {
                    // The sheet of `#REF!A1` is gone.
                    true => self.qualified(end, || RefScope::Sheets),
                    false => Token::Other(end),
                }
            }
            '[' => match self.bracket_end(at) {
                Some(end) => self.word_at(at, end),
                None => Token::Other(at + 1),
            },
            _ if ch == '\'' || ch == '$' || is_word_char(ch) => self.word_at(at, at),
            _ => Token::Other(at + ch.len_utf8()),
        }
    }

    /// The token that starts at `start` with the quoted name or the word at
    /// `name_start`. A bracket stands between the two: the workbook of a sheet,
    /// or the end of a structured reference.
    fn word_at(&self, start: usize, name_start: usize) -> Token<'t> {
        let text = self.text;
        let Some(name) = name_at(text, name_start) else {
            return Token::Other(text.len());
        };
        let has_bracket = name_start > start;
        if has_bracket || name.end > name_start {
            if let Some(at) = qualified_at(text, name.end) {
                return self.qualified(at, || {
                    if name.is_quoted && name.text.contains(':') {
                        RefScope::Sheets
                    } else if has_bracket {
                        RefScope::Sheet(Cow::Borrowed(&text[start..name.end]))
                    } else {
                        RefScope::Sheet(name.text)
                    }
                });
            }
            let may_be_first = has_bracket || name.is_quoted || !reads_as_cell(&name.text);
            if may_be_first && text[name.end..].starts_with(':') {
                // Excel writes a sheet in quotes behind a colon where it is the
                // sheet of the second operand of a range: `Rate:'Data'!B2`.
                let second = name_at(text, name.end + 1)
                    .filter(|last| !last.is_quoted && last.end > name.end + 1);
                if let Some(at) = second.and_then(|last| qualified_at(text, last.end)) {
                    return self.qualified(at, || RefScope::Sheets);
                }
            }
        }
        if has_bracket || name.is_quoted {
            return Token::Other(operand_end(text, name.end));
        }
        match parse_area_at(text, start) {
            Some(parsed) => Token::Reference(ParsedReference {
                parsed,
                scope: RefScope::Local,
            }),
            None => Token::Other(operand_end(text, start)),
        }
    }

    /// The token whose sheet name ends before `at`: a reference to `scope`, or
    /// the sheet name with the name or function that it qualifies.
    fn qualified(&self, at: usize, scope: impl FnOnce() -> RefScope<'t>) -> Token<'t> {
        match parse_area_at(self.text, at) {
            Some(parsed) => Token::Reference(ParsedReference {
                parsed,
                scope: scope(),
            }),
            None => Token::Other(operand_end(self.text, at)),
        }
    }

    /// The end of the bracket at `at`.
    fn bracket_end(&mut self, at: usize) -> Option<usize> {
        let text = self.text;
        if self.unbalanced.is_none() {
            let end = nested_bracket_end(text, at);
            if end.is_some() {
                return end;
            }
        }
        let last = *self
            .unbalanced
            .get_or_insert_with(|| text.rfind(']').unwrap_or(0));
        if last < at {
            return None;
        }
        text[at..].find(']').map(|offset| at + offset + 1)
    }
}

fn end_of_string_literal(text: &str, start: usize) -> usize {
    let bytes = text.as_bytes();
    let mut i = start + 1;
    while i < bytes.len() {
        if bytes[i] != b'"' {
            let ch = text[i..]
                .chars()
                .next()
                .expect("index must remain on a UTF-8 boundary");
            i += ch.len_utf8();
            continue;
        }
        if bytes.get(i + 1) == Some(&b'"') {
            i += 2;
        } else {
            return i + 1;
        }
    }
    bytes.len()
}

fn format_shifted_ref(col: u32, row: u32, abs_col: bool, abs_row: bool) -> Result<String> {
    if !(1..=MAX_ROWS).contains(&row) {
        return Err(Error::InvalidRowNumber(row));
    }
    let col_name = column_number_to_name(col)?;
    Ok(format!(
        "{}{}{}{}",
        if abs_col { "$" } else { "" },
        col_name,
        if abs_row { "$" } else { "" },
        row
    ))
}

fn format_endpoint(endpoint: &RefEndpoint, out: &mut String) -> Result<()> {
    match (endpoint.col, endpoint.row) {
        (Some(col), Some(row)) => {
            out.push_str(&format_shifted_ref(
                col,
                row,
                endpoint.abs_col,
                endpoint.abs_row,
            )?);
        }
        (Some(col), None) => {
            let name = column_number_to_name(col)?;
            if endpoint.abs_col {
                out.push('$');
            }
            out.push_str(&name);
        }
        (None, Some(row)) => {
            if !(1..=MAX_ROWS).contains(&row) {
                return Err(Error::InvalidRowNumber(row));
            }
            if endpoint.abs_row {
                out.push('$');
            }
            out.push_str(&row.to_string());
        }
        (None, None) => {
            return Err(Error::Internal(
                "reference endpoint has no coordinate".to_string(),
            ))
        }
    }
    Ok(())
}

/// The text of `area` with `joint` between the ends of a range.
fn format_area(area: &RefArea, joint: &str) -> Result<String> {
    let mut out = String::new();
    format_endpoint(&area.start, &mut out)?;
    if let Some(end) = &area.end {
        out.push_str(joint);
        format_endpoint(end, &mut out)?;
    }
    Ok(out)
}

fn checked_shifted_len_add(total: usize, value: usize) -> Result<usize> {
    total
        .checked_add(value)
        .ok_or_else(|| Error::Internal("shifted formula length overflow".to_string()))
}

trait RefSink {
    fn emit(&mut self, text: &str) -> Result<()>;
}

impl RefSink for String {
    fn emit(&mut self, text: &str) -> Result<()> {
        self.push_str(text);
        Ok(())
    }
}

struct LenSink(usize);

impl RefSink for LenSink {
    fn emit(&mut self, text: &str) -> Result<()> {
        self.0 = checked_shifted_len_add(self.0, text.len())?;
        Ok(())
    }
}

/// Scan formula text with a [`Scanner`] and rewrite every reference through
/// `edit`, which receives it with the sheets it points into. All other text is
/// copied verbatim.
fn rewrite_references<S, C>(text: &str, sink: &mut S, mut edit: C) -> Result<()>
where
    S: RefSink,
    C: FnMut(&RefScope<'_>, &RefArea) -> Result<RefEdit>,
{
    let mut scanner = Scanner::new(text);
    let mut at = 0usize;
    let mut copied = 0usize;
    while at < text.len() {
        let ParsedReference { parsed, scope } = match scanner.token_at(at) {
            Token::Other(end) => {
                at = end;
                continue;
            }
            Token::Reference(reference) => reference,
        };
        at = parsed.range.end;
        let new = match edit(&scope, &parsed.area)? {
            RefEdit::Keep => continue,
            RefEdit::Replace(area) => Cow::Owned(format_area(&area, &text[parsed.joint])?),
            RefEdit::Delete => Cow::Borrowed("#REF!"),
        };
        sink.emit(&text[copied..parsed.range.start])?;
        sink.emit(&new)?;
        copied = at;
    }
    sink.emit(&text[copied..])
}

/// Pin the end of a range to the last row and column when a shift moves it
/// past them while the start stays on the grid.
fn clamp_range_to_grid(start: &mut RefEndpoint, end: &mut RefEndpoint) {
    fn clamp(first: &mut Option<u32>, second: &mut Option<u32>, max: u32) {
        if let (Some(first), Some(second)) = (first, second) {
            if (*first).min(*second) <= max {
                *first = (*first).min(max);
                *second = (*second).min(max);
            }
        }
    }
    clamp(&mut start.col, &mut end.col, MAX_COLUMNS);
    clamp(&mut start.row, &mut end.row, MAX_ROWS);
}

/// Moves the endpoints of `area` through `shift_cell`, which receives
/// `(col, row, abs_col, abs_row)` and returns the new `(col, row)`.
///
/// Every form of reference that is filled, shared, or copied passes through
/// here. An endpoint of a whole row has no column and one of a whole column no
/// row: `shift_cell` receives 1 in its place, and the result for it is dropped.
fn shift_area<F>(area: &RefArea, shift_cell: F) -> RefArea
where
    F: Fn(u32, u32, bool, bool) -> (u32, u32),
{
    let shift = |endpoint: RefEndpoint| {
        let (col, row) = shift_cell(
            endpoint.col.unwrap_or(1),
            endpoint.row.unwrap_or(1),
            endpoint.abs_col,
            endpoint.abs_row,
        );
        RefEndpoint {
            col: endpoint.col.and(Some(col)),
            row: endpoint.row.and(Some(row)),
            ..endpoint
        }
    };
    RefArea {
        start: shift(area.start),
        end: area.end.map(shift),
    }
}

/// Adapt a per-cell callback to [`rewrite_references`] for the references in
/// the scopes that `is_wanted` selects. With `clamp_ranges`, a range that the
/// callback extends past the grid is pinned to its edge; without it, that is an
/// error, as it is for a cell.
fn cell_callback_edit<F, P>(
    is_wanted: P,
    shift_cell: F,
    clamp_ranges: bool,
) -> impl FnMut(&RefScope<'_>, &RefArea) -> Result<RefEdit>
where
    F: Fn(u32, u32, bool, bool) -> (u32, u32),
    P: Fn(&RefScope<'_>) -> bool,
{
    move |scope, area| {
        if !is_wanted(scope) {
            return Ok(RefEdit::Keep);
        }
        let mut shifted = shift_area(area, &shift_cell);
        if let Some(end) = shifted.end.as_mut().filter(|_| clamp_ranges) {
            clamp_range_to_grid(&mut shifted.start, end);
        }
        Ok(RefEdit::Replace(shifted))
    }
}

/// The shift of a formula that moves from the cell `from` to the cell `to`,
/// both `(col, row)`: relative coordinates move by the distance, absolute ones
/// stay. A coordinate that would leave the grid stops at its edge.
pub(crate) fn move_within_grid(
    from: (u32, u32),
    to: (u32, u32),
) -> impl Fn(u32, u32, bool, bool) -> (u32, u32) + Copy {
    let moved = |value: u32, from: u32, to: u32, max: u32| {
        let value = i64::from(value) + i64::from(to) - i64::from(from);
        value.clamp(1, i64::from(max)) as u32
    };
    move |col, row, abs_col, abs_row| {
        (
            if abs_col {
                col
            } else {
                moved(col, from.0, to.0, MAX_COLUMNS)
            },
            if abs_row {
                row
            } else {
                moved(row, from.1, to.1, MAX_ROWS)
            },
        )
    }
}

/// Shift cell references, respecting absolute markers.
///
/// The callback receives `(col, row, abs_col, abs_row)` and must return the
/// new `(col, row)` values.  This allows callers to skip shifting when a
/// reference is absolute.
#[cfg(test)]
pub(crate) fn shift_cell_references_with_abs<F>(text: &str, shift_cell: F) -> Result<String>
where
    F: Fn(u32, u32, bool, bool) -> (u32, u32) + Copy,
{
    shift_cell_references_with_abs_and_scope(text, true, |_| true, shift_cell)
}

/// Shifts every reference of a formula that is filled, shared, or copied, on
/// whatever sheets it points into. `shift_cell` is as for [`shift_area`]; a
/// coordinate that it moves off the grid is an error.
pub(crate) fn shift_all_references<F>(text: &str, shift_cell: F) -> Result<String>
where
    F: Fn(u32, u32, bool, bool) -> (u32, u32) + Copy,
{
    shift_with_capacity(
        text,
        text.len(),
        cell_callback_edit(|_| true, shift_cell, false),
    )
}

/// [`shift_all_references`] after the caller has admitted the exact output size.
pub(crate) fn shift_cell_references_with_abs_preallocated<F>(
    text: &str,
    output_len: usize,
    shift_cell: F,
) -> Result<String>
where
    F: Fn(u32, u32, bool, bool) -> (u32, u32) + Copy,
{
    let shifted = shift_with_capacity(
        text,
        output_len,
        cell_callback_edit(|_| true, shift_cell, false),
    )?;
    debug_assert_eq!(shifted.len(), output_len);
    Ok(shifted)
}

/// Returns the exact byte length of the result of [`shift_all_references`]
/// without allocating the proportional output string.
pub(crate) fn shifted_cell_references_len_with_abs<F>(text: &str, shift_cell: F) -> Result<usize>
where
    F: Fn(u32, u32, bool, bool) -> (u32, u32) + Copy,
{
    let mut sink = LenSink(0);
    rewrite_references(
        text,
        &mut sink,
        cell_callback_edit(|_| true, shift_cell, false),
    )?;
    Ok(sink.0)
}

/// Shift references selected independently by their local or qualified scope.
///
/// Qualified sheet names are unquoted before they are passed to the predicate;
/// escaped apostrophes are restored to a single apostrophe. 3-D references are
/// never in scope: moving the cells of one sheet does not change them.
///
/// A range whose end the callback moves past the last row or column ends there
/// instead. A cell, or a whole range, outside the grid is an error.
pub(crate) fn shift_cell_references_with_abs_and_scope<F, P>(
    text: &str,
    shift_local: bool,
    shift_qualified_sheet: P,
    shift_cell: F,
) -> Result<String>
where
    F: Fn(u32, u32, bool, bool) -> (u32, u32) + Copy,
    P: Fn(&str) -> bool + Copy,
{
    let is_wanted = |scope: &RefScope<'_>| scope.selects(shift_local, shift_qualified_sheet);
    shift_with_capacity(
        text,
        text.len(),
        cell_callback_edit(is_wanted, shift_cell, true),
    )
}

/// Rewrites every reference of `text` through `edit` into a string that starts
/// with room for `capacity` bytes.
fn shift_with_capacity<C>(text: &str, capacity: usize, edit: C) -> Result<String>
where
    C: FnMut(&RefScope<'_>, &RefArea) -> Result<RefEdit>,
{
    let mut out = String::new();
    out.try_reserve_exact(capacity)
        .map_err(|_| Error::Internal("shifted formula allocation failed".to_string()))?;
    rewrite_references(text, &mut out, edit)?;
    Ok(out)
}

/// Apply a structural row/column edit to every in-scope reference in a
/// formula. References to cells that are removed or pushed off the grid become
/// `#REF!`; ranges that partially overlap a removed band shrink, and ranges
/// that an insertion extends past the grid end at its edge. Whole-row and
/// whole-column references shift on their own axis only.
pub(crate) fn shift_references_structural<P>(
    text: &str,
    shift_local: bool,
    shift_qualified_sheet: P,
    edit: StructuralShift,
) -> Result<String>
where
    P: Fn(&str) -> bool + Copy,
{
    shift_with_capacity(text, text.len(), |scope, area| {
        Ok(if scope.selects(shift_local, shift_qualified_sheet) {
            edit.apply(area)
        } else {
            RefEdit::Keep
        })
    })
}

/// [`shift_references_structural`] for a formula that lists stored ranges, such
/// as a print area. An insertion that would push part of one off the grid is an
/// error, as in [`shift_sqref_structural`].
pub(crate) fn shift_stored_references_structural<P>(
    text: &str,
    shift_local: bool,
    shift_qualified_sheet: P,
    edit: StructuralShift,
) -> Result<String>
where
    P: Fn(&str) -> bool + Copy,
{
    shift_with_capacity(text, text.len(), |scope, area| {
        if scope.selects(shift_local, shift_qualified_sheet) {
            edit.apply_to_content(area)
        } else {
            Ok(RefEdit::Keep)
        }
    })
}

/// Apply a structural edit to a space-separated sqref list.
///
/// Entries fully inside a removed band are dropped and partially covered
/// entries shrink. Returns `None` when every entry was removed. Tokens that
/// are not plain references are preserved verbatim.
///
/// # Errors
///
/// The entries address stored data, so an insertion that pushes an entry or a
/// part of it off the grid is an error. An entry that ends on the last row or
/// column already stays there.
pub(crate) fn shift_sqref_structural(sqref: &str, edit: StructuralShift) -> Result<Option<String>> {
    let mut kept = Vec::new();
    let mut saw_entry = false;
    for piece in sqref.split_whitespace() {
        saw_entry = true;
        match parse_area_at(piece, 0) {
            Some(ParsedArea { area, range, .. }) if range.end == piece.len() => {
                match edit.apply_to_content(&area)? {
                    RefEdit::Delete => {}
                    RefEdit::Keep => kept.push(piece.to_string()),
                    RefEdit::Replace(area) => kept.push(format_area(&area, ":")?),
                }
            }
            _ => kept.push(piece.to_string()),
        }
    }
    if !saw_entry {
        return Ok(Some(sqref.to_string()));
    }
    if kept.is_empty() {
        return Ok(None);
    }
    Ok(Some(kept.join(" ")))
}

/// Returns true when `reference` is a single cell or a range whose two
/// endpoints address the same cell.
pub(crate) fn is_single_cell_reference(reference: &str) -> bool {
    match parse_area_at(reference, 0) {
        Some(ParsedArea { area, range, .. }) if range.end == reference.len() => match area.end {
            None => area.start.col.is_some() && area.start.row.is_some(),
            Some(last) => {
                area.start.col.is_some()
                    && area.start.row.is_some()
                    && area.start.col == last.col
                    && area.start.row == last.row
            }
        },
        _ => false,
    }
}

/// Rewrite the formula of a row copied by `duplicate_row` into `target_row`.
///
/// Relative rows move with the copy (`+1`). Absolute rows on the edited sheet
/// follow the structural row insertion at `target_row`; absolute rows on other
/// sheets stay unchanged. As in [`StructuralShift::apply`], a range ends at the
/// last row at the latest, and a reference that leaves the grid is deleted.
pub(crate) fn shift_duplicated_row_references<P>(
    text: &str,
    is_target_sheet: P,
    target_row: u32,
) -> Result<String>
where
    P: Fn(&str) -> bool + Copy,
{
    let insertion = StructuralShift::InsertRows {
        start: target_row,
        count: 1,
    };
    shift_with_capacity(text, text.len(), |scope, area| {
        let on_target = scope.selects(true, is_target_sheet);
        let RefArea { mut start, mut end } = shift_area(area, |col, row, _, abs_row| {
            let row = if !abs_row {
                row.saturating_add(1)
            } else if on_target {
                insertion.shift_index(row).unwrap_or(row)
            } else {
                row
            };
            (col, row)
        });
        if let Some(end) = &mut end {
            clamp_range_to_grid(&mut start, end);
        }
        // Clamping leaves a row past the grid only when the whole area is.
        if start.row.is_some_and(|row| row > MAX_ROWS) {
            return Ok(RefEdit::Delete);
        }
        Ok(RefEdit::Replace(RefArea { start, end }))
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::formula::ast::{CellReference, Expr};
    use crate::formula::parser::parse_formula;

    #[test]
    fn test_shift_cell_refs_basic() {
        let shifted =
            shift_cell_references_with_abs("SUM(A2:B2)", |col, row, _, _| (col, row + 1)).unwrap();
        assert_eq!(shifted, "SUM(A3:B3)");
    }

    #[test]
    fn test_shift_cell_refs_preserves_absolute() {
        let shifted =
            shift_cell_references_with_abs("$A$1:B2", |col, row, _, _| (col + 2, row)).unwrap();
        assert_eq!(shifted, "$C$1:D2");
    }

    #[test]
    fn test_shift_cell_refs_with_sheet_prefix() {
        let shifted = shift_cell_references_with_abs_and_scope(
            "Sheet1!A1+'Other Sheet'!B2+A1",
            true,
            |sheet| sheet == "Sheet1",
            |col, row, _, _| (col + 1, row + 1),
        )
        .unwrap();
        assert_eq!(shifted, "Sheet1!B2+'Other Sheet'!B2+B2");
    }

    #[test]
    fn test_shift_cell_refs_skips_string_literals_and_function_identifiers() {
        let shifted =
            shift_cell_references_with_abs("=\"A1\"&LOG10(A1)&SUM(B2)", |col, row, _, _| {
                (col + 1, row + 1)
            })
            .unwrap();
        assert_eq!(shifted, "=\"A1\"&LOG10(B2)&SUM(C3)");
    }

    #[test]
    fn test_shift_cell_refs_preserves_non_ascii_text() {
        let shifted = shift_cell_references_with_abs("=SUM(A1)+한글+B2", |col, row, _, _| {
            (col + 1, row + 1)
        })
        .unwrap();
        assert_eq!(shifted, "=SUM(B2)+한글+C3");
    }

    #[test]
    fn test_shift_cell_refs_parses_escaped_quoted_sheet_name() {
        let shifted = shift_cell_references_with_abs_and_scope(
            "'O''Brien'!$A$1+Sheet2!B2",
            true,
            |sheet| sheet == "O'Brien",
            |col, row, abs_col, abs_row| {
                (
                    if abs_col { col } else { col + 1 },
                    if abs_row { row } else { row + 1 },
                )
            },
        )
        .unwrap();
        assert_eq!(shifted, "'O''Brien'!$A$1+Sheet2!B2");
    }

    #[test]
    fn test_shift_cell_refs_selects_local_and_qualified_scopes_independently() {
        let qualified_only = shift_cell_references_with_abs_and_scope(
            "A1+Sheet1!B2",
            false,
            |sheet| sheet == "Sheet1",
            |col, row, _, _| (col + 1, row + 1),
        )
        .unwrap();
        assert_eq!(qualified_only, "A1+Sheet1!C3");

        let local_only = shift_cell_references_with_abs_and_scope(
            "A1+Sheet1!B2",
            true,
            |_| false,
            |col, row, _, _| (col + 1, row + 1),
        )
        .unwrap();
        assert_eq!(local_only, "B2+Sheet1!B2");
    }

    #[test]
    fn test_shift_cell_refs_skips_structured_and_three_dimensional_references() {
        let shifted = shift_cell_references_with_abs(
            "=SUM(Table1[A1])+Sheet1:Sheet3!A1+A1",
            |col, row, _, _| (col + 1, row + 1),
        )
        .unwrap();
        assert_eq!(shifted, "=SUM(Table1[A1])+Sheet1:Sheet3!A1+B2");
    }

    #[test]
    fn a_quoted_sheet_behind_a_colon_belongs_to_the_second_operand() {
        // Excel reads the word before the colon as a name here, and only
        // sheets quoted together, or an unquoted second one, as a span.
        let shifted = shift_cell_references_with_abs(
            "Rate:'Sheet Three'!B2+'Sheet One':Sheet3!B2+'Sheet One:Sheet Three'!C3+A1",
            |col, row, _, _| (col + 1, row + 1),
        )
        .unwrap();
        assert_eq!(
            shifted,
            "Rate:'Sheet Three'!C3+'Sheet One':Sheet3!B2+'Sheet One:Sheet Three'!C3+B2"
        );
    }

    #[test]
    fn test_shift_cell_refs_treats_external_and_unicode_qualifiers_as_qualified() {
        let shifted = shift_cell_references_with_abs_and_scope(
            "[Book.xlsx]Sheet1!A1+한국어!B2+A1",
            false,
            |sheet| sheet == "한국어",
            |col, row, _, _| (col + 1, row + 1),
        )
        .unwrap();
        assert_eq!(shifted, "[Book.xlsx]Sheet1!A1+한국어!C3+A1");
    }

    #[test]
    fn test_shift_cell_refs_treats_quoted_external_reference_as_qualified() {
        let shifted = shift_cell_references_with_abs_and_scope(
            "'[Book.xlsx]Sheet1'!A1+A1",
            false,
            |sheet| sheet == "Sheet1",
            |col, row, _, _| (col + 1, row + 1),
        )
        .unwrap();
        assert_eq!(shifted, "'[Book.xlsx]Sheet1'!A1+A1");
    }

    #[test]
    fn test_shift_cell_refs_inherits_qualified_scope_for_range_endpoints() {
        let shifted = shift_cell_references_with_abs_and_scope(
            "Sheet1!$A$2:$A$3+'한국어'!B2:C2",
            false,
            |sheet| matches!(sheet, "Sheet1" | "한국어"),
            |col, row, _, _| (col, row + 1),
        )
        .unwrap();
        assert_eq!(shifted, "Sheet1!$A$3:$A$4+'한국어'!B3:C3");
    }

    #[test]
    fn test_shift_cell_refs_rejects_out_of_grid_shift_results() {
        let above_max = shift_cell_references_with_abs("A1048576", |col, row, _, _| (col, row + 1));
        assert!(matches!(
            above_max,
            Err(crate::error::Error::InvalidRowNumber(1_048_577))
        ));

        let below_min = shift_cell_references_with_abs("A1", |col, row, _, _| (col, row - 1));
        assert!(matches!(
            below_min,
            Err(crate::error::Error::InvalidRowNumber(0))
        ));
    }

    #[test]
    fn test_shift_cell_refs_rejects_function_with_whitespace_and_invalid_row() {
        let shifted = shift_cell_references_with_abs("LOG10 (A1)+A1048577+A1", |col, row, _, _| {
            (col + 1, row + 1)
        })
        .unwrap();
        assert_eq!(shifted, "LOG10 (B2)+A1048577+B2");
    }

    #[test]
    fn test_shift_cell_refs_respects_unicode_identifier_boundaries() {
        let shifted =
            shift_cell_references_with_abs("이름A1값+A1", |col, row, _, _| (col + 1, row + 1))
                .unwrap();
        assert_eq!(shifted, "이름A1값+B2");
    }

    #[test]
    fn shifted_length_matches_output_without_materializing_it() {
        let formula = "SUM(A1:B2)+'Other Sheet'!$C$3+\u{d55c}\u{ae00}+\u{d568}\u{c218}(A1)";
        let shift = |col, row, abs_col, abs_row| {
            (
                if abs_col { col } else { col + 25 },
                if abs_row { row } else { row + 9_999 },
            )
        };
        let expected = shift_cell_references_with_abs(formula, shift).unwrap();

        let output_len = shifted_cell_references_len_with_abs(formula, shift).unwrap();
        assert_eq!(output_len, expected.len());
        assert_eq!(
            shift_cell_references_with_abs_preallocated(formula, output_len, shift).unwrap(),
            expected
        );
    }

    #[test]
    fn shifted_length_rejects_out_of_grid_results() {
        let error =
            shifted_cell_references_len_with_abs("XFD1048576", |col, row, _, _| (col + 1, row))
                .unwrap_err();

        assert!(matches!(error, Error::InvalidColumnNumber(16_385)));
    }

    #[test]
    fn unmatched_bracket_prefixes_are_scanned_once_and_later_refs_still_shift() {
        let formula = format!("{}A1", "[".repeat(10_000));
        let shift = |col, row, _, _| (col + 1, row + 1);
        let output_len = shifted_cell_references_len_with_abs(&formula, shift).unwrap();
        let shifted =
            shift_cell_references_with_abs_preallocated(&formula, output_len, shift).unwrap();

        assert_eq!(output_len, formula.len());
        assert!(shifted.ends_with("B2"));
        assert_eq!(&shifted[..10_000], "[".repeat(10_000));
    }

    fn structural(text: &str, edit: StructuralShift) -> String {
        shift_references_structural(text, true, |_| true, edit).unwrap()
    }

    const REMOVE_ROW_5: StructuralShift = StructuralShift::RemoveRows { start: 5, count: 1 };
    const REMOVE_COL_B: StructuralShift = StructuralShift::RemoveCols { start: 2, count: 1 };

    #[test]
    fn structural_removal_invalidates_cells_and_shrinks_ranges() {
        assert_eq!(structural("A5", REMOVE_ROW_5), "#REF!");
        assert_eq!(structural("$A$5+A6", REMOVE_ROW_5), "#REF!+A5");
        assert_eq!(structural("SUM(A1:A5)", REMOVE_ROW_5), "SUM(A1:A4)");
        assert_eq!(structural("SUM(A5:A9)", REMOVE_ROW_5), "SUM(A5:A8)");
        assert_eq!(structural("SUM(A9:A5)", REMOVE_ROW_5), "SUM(A8:A5)");
        assert_eq!(structural("SUM(A5:B5)", REMOVE_ROW_5), "SUM(#REF!)");
        assert_eq!(
            structural("SUM(Sheet1!A5)", REMOVE_ROW_5),
            "SUM(Sheet1!#REF!)"
        );
        assert_eq!(structural("SUM(A1:C1)", REMOVE_COL_B), "SUM(A1:B1)");
        assert_eq!(structural("B1+C1", REMOVE_COL_B), "#REF!+B1");
    }

    #[test]
    fn structural_shift_handles_whole_rows_and_columns() {
        let insert_col_a = StructuralShift::InsertCols { start: 1, count: 1 };
        let insert_row_2 = StructuralShift::InsertRows { start: 2, count: 3 };
        assert_eq!(
            structural("SUM(A:A)+SUM($A:$C)", insert_col_a),
            "SUM(B:B)+SUM($B:$D)"
        );
        assert_eq!(
            structural("SUM(1:1)+SUM($2:3)", insert_col_a),
            "SUM(1:1)+SUM($2:3)"
        );
        assert_eq!(
            structural("SUM(1:1)+SUM($2:3)", insert_row_2),
            "SUM(1:1)+SUM($5:6)"
        );
        assert_eq!(structural("SUM(A:A)", insert_row_2), "SUM(A:A)");
        assert_eq!(
            structural("SUM(5:5)+SUM(4:6)", REMOVE_ROW_5),
            "SUM(#REF!)+SUM(4:5)"
        );
        assert_eq!(
            structural("SUM(B:B)+SUM(A:C)", REMOVE_COL_B),
            "SUM(#REF!)+SUM(A:B)"
        );
        assert_eq!(structural("SUM(2:1048576)", insert_row_2), "SUM(5:1048576)");
        assert_eq!(
            structural("'My Sheet'!$A:$A+[1]Data!B:B", insert_col_a),
            "'My Sheet'!$B:$B+[1]Data!C:C"
        );
    }

    #[test]
    fn insertions_pin_range_ends_and_delete_what_leaves_the_grid() {
        let rows = StructuralShift::InsertRows { start: 2, count: 2 };
        let cols = StructuralShift::InsertCols { start: 2, count: 2 };
        assert_eq!(structural("A2:$A$1048576", rows), "A4:$A$1048576");
        assert_eq!(structural("$A$1048576:A2", rows), "$A$1048576:A4");
        assert_eq!(structural("$B1:XFD$1", cols), "$D1:XFD$1");
        assert_eq!(structural("A1048574+A1048575", rows), "A1048576+#REF!");
        assert_eq!(structural("A1048575:B1048576", rows), "#REF!");
        assert_eq!(structural("XFC:XFD+XFB:XFB", cols), "#REF!+XFD:XFD");

        assert_eq!(
            shift_sqref_structural("B2:B1048576 C2", rows).unwrap(),
            Some("B4:B1048576 C4".to_string())
        );
        assert!(matches!(
            shift_sqref_structural("C2 B1048575:B1048576", rows),
            Err(Error::InvalidRowNumber(1_048_577))
        ));
        assert!(matches!(
            shift_sqref_structural("XFD1", cols),
            Err(Error::InvalidColumnNumber(16_386))
        ));
    }

    #[test]
    fn only_the_scoped_callback_api_clamps_ranges() {
        let shift = |col, row, _, _| (col, row + 1);
        let scoped = |text| shift_cell_references_with_abs_and_scope(text, true, |_| true, shift);
        assert_eq!(scoped("B1:B1048576").unwrap(), "B2:B1048576");
        assert!(scoped("B1048576").is_err());
        assert!(scoped("A1048576:B1048576").is_err());
        assert!(shifted_cell_references_len_with_abs("B1:B1048576", shift).is_err());
    }

    #[test]
    fn whole_line_parsing_skips_strings_functions_and_non_references() {
        let insert_col_a = StructuralShift::InsertCols { start: 1, count: 1 };
        let insert_row_1 = StructuralShift::InsertRows { start: 1, count: 1 };
        assert_eq!(
            structural("LEN(\"AB:AC\")+LOG10(2)+Table1[[A]:[B]]", insert_col_a),
            "LEN(\"AB:AC\")+LOG10(2)+Table1[[A]:[B]]"
        );
        assert_eq!(
            structural("TIME(1,2,3)+1.5", insert_row_1),
            "TIME(1,2,3)+1.5"
        );
        assert_eq!(structural("ABCD:ABCE+0:1", insert_row_1), "ABCD:ABCE+0:1");
        assert_eq!(structural("Name1:Name2", insert_col_a), "Name1:Name2");
    }

    #[test]
    fn three_dimensional_ranges_are_skipped_whole() {
        let insert_row_1 = StructuralShift::InsertRows { start: 1, count: 1 };
        assert_eq!(
            structural("Sheet1:Sheet3!A1:B2+Sheet1:Sheet3!1:2+A1", insert_row_1),
            "Sheet1:Sheet3!A1:B2+Sheet1:Sheet3!1:2+A2"
        );
    }

    #[test]
    fn every_form_of_reference_moves_with_its_formula() {
        let cases = [
            ("A1+$A1+A$1+$A$1+a1", "B3+$A3+B$1+$A$1+B3"),
            ("A1:$B$2+$C3:D$4", "B3:$B$2+$C5:E$4"),
            ("3:3+$3:$3+3:$5+$3:5", "5:5+$3:$3+5:$5+$3:7"),
            ("C:C+$C:$C+c:$e+$C:E", "D:D+$C:$C+D:$E+$C:F"),
            ("Oth!3:3+'My Sheet'!C:$D", "Oth!5:5+'My Sheet'!D:$D"),
            ("[1]Oth!A1+'[1]My Sheet'!3:3", "[1]Oth!B3+'[1]My Sheet'!5:5"),
            (
                "Jan:Dec!A1+'Jan 1:Dec 1'!C:C",
                "Jan:Dec!B3+'Jan 1:Dec 1'!D:D",
            ),
            ("'a b':Dec!$A3+Jan:'c d'!3:4", "'a b':Dec!$A5+Jan:'c d'!5:6"),
            ("'C:\\[B.xlsx]S'!A1", "'C:\\[B.xlsx]S'!B3"),
        ];
        let unmoved = [
            "Tax_Rate+Rate1+Q1_total+XFE1+LOG10(2)",
            "\"A1:B2 3:3\"&\"C:C\"",
            "Tab[A1]+Tab[[#This Row],[C:C]]+Tab[a'] 3:3]",
        ];
        let shift = move_within_grid((3, 7), (4, 9));
        for (text, expected) in cases.into_iter().chain(unmoved.map(|text| (text, text))) {
            assert_eq!(shift_all_references(text, shift).unwrap(), expected);
        }
    }

    #[test]
    fn relative_references_stop_at_the_edge_of_the_grid() {
        let moved = |text, from, to| {
            let shift = move_within_grid(from, to);
            shift_all_references(text, shift).unwrap()
        };
        assert_eq!(moved("B2+2:3+B:C", (5, 5), (3, 3)), "A1+1:1+A:A");
        assert_eq!(moved("$B2+$2:3", (5, 5), (3, 3)), "$B1+$2:1");
        assert_eq!(
            moved("XFC1048575+1048575:1048576+XFC:XFD", (1, 1), (3, 3)),
            "XFD1048576+1048576:1048576+XFD:XFD"
        );
        // A fill reports what the callback moves off the grid.
        let down = |col, row, _, _| (col, row + 1);
        assert!(matches!(
            shift_all_references("1048576:1048576", down),
            Err(Error::InvalidRowNumber(1_048_577))
        ));
        assert_eq!(shift_all_references("XFD:XFD", down).unwrap(), "XFD:XFD");
    }

    #[test]
    fn sqref_shift_drops_and_shrinks_entries() {
        assert_eq!(shift_sqref_structural("A5", REMOVE_ROW_5).unwrap(), None);
        assert_eq!(
            shift_sqref_structural("A5 B4:B6 C7", REMOVE_ROW_5).unwrap(),
            Some("B4:B5 C6".to_string())
        );
        assert_eq!(
            shift_sqref_structural("", REMOVE_ROW_5).unwrap(),
            Some(String::new())
        );
        assert!(is_single_cell_reference("C5:C5"));
        assert!(!is_single_cell_reference("C5:C6"));
    }

    #[test]
    fn duplicated_row_references_follow_copy_and_insertion() {
        let shifted = shift_duplicated_row_references(
            "A$10+A10+Sheet1!A$10+Other!A$10+A$2+A2+$5:$5+B:B+Jan:Dec!A2:A$10",
            |sheet| sheet == "sheet1" || sheet == "Sheet1",
            6,
        )
        .unwrap();
        assert_eq!(
            shifted,
            "A$11+A11+Sheet1!A$11+Other!A$10+A$2+A3+$5:$5+B:B+Jan:Dec!A3:A$10"
        );
    }

    #[test]
    fn quoted_names_resolve_from_every_apostrophe_start() {
        let insert_row_1 = StructuralShift::InsertRows { start: 1, count: 1 };
        let cases = [
            ("''''!A1", "''''!A2"),
            ("'''a'''!A1", "'''a'''!A2"),
            // Without its end, a name reaches to the end of the text.
            ("''Sheet'!A1", "''Sheet'!A1"),
            ("A1+'unterminated!A1", "A2+'unterminated!A1"),
            ("'a:b'!A1+B1", "'a:b'!A1+B2"),
            ("'a':'b''c'!A1+B1", "'a':'b''c'!A2+B2"),
            ("a:''''!A1+B1", "a:''''!A2+B2"),
            ("'a''':A1+B1", "'a''':A2+B2"),
            ("\"it's\"&'S'!A1&\"'!\"", "\"it's\"&'S'!A2&\"'!\""),
        ];
        for (text, expected) in cases {
            assert_eq!(structural(text, insert_row_1), expected, "{text}");
        }

        let scoped = shift_references_structural(
            "'O''Brien''s'!A1+'Other'!A1+''''!A1",
            false,
            |sheet| sheet == "O'Brien's" || sheet == "'",
            insert_row_1,
        )
        .unwrap();
        assert_eq!(scoped, "'O''Brien''s'!A2+'Other'!A1+''''!A2");
    }

    /// Text that holds no reference, whatever it looks like.
    const NO_REFERENCE: [&str; 38] = [
        "'Sales Q1'!Rate",
        "'Sales Q1'! Rate",
        "'Sales Q1'!Rate.A1",
        "'Sales Q1'!#REF!",
        "'Sales Q1'!Tab[A1]",
        "'Sales Q1'!Fn(1)",
        "'Q1 it''s A5'!Q1_total",
        "'''Q1 A5'''!Rate",
        "'A1+B2:C3'!Rate",
        "'[Book A1.xlsx]Sales Q1'!Rate",
        "'C:\\A1\\[B1.xlsx]Sales Q1'!Rate",
        "'Sales Q1':'Sales Q2'!Rate",
        "[Book A1.xlsx]Data!Rate",
        "[1]!Rate",
        "Q1!Rate",
        "Data.A1!Rate",
        "\u{d55c}\u{ae00}Q1!Rate",
        "Q1_total",
        "Rate.A1",
        "A1.Rate",
        "_A1",
        "\\A1",
        "Rate\\A1",
        "A1?",
        "\u{e9}A1",
        "e\u{301}A1",
        "XFE1",
        "A0",
        "R1C1",
        "R[1]C[1]",
        "Tab1[A1]",
        "T1[[#This Row],[A1]:[B2]]",
        "Tab[a'] A1]",
        "[@[A1 B2]]",
        "\"A1 'Q1\"\"B2\"",
        "#N/A",
        "#DIV/0!",
        "LOG10(100)",
    ];

    /// Which sheets a prefix of a generated reference names.
    #[derive(Debug, Clone, Copy, PartialEq)]
    enum Named {
        /// The sheet of the formula.
        Own,
        /// `Sales Q1`, the sheet that an edit changes.
        Edited,
        Other,
        Several,
    }

    const PREFIXES: [(&str, Named); 26] = [
        ("", Named::Own),
        ("", Named::Own),
        ("", Named::Own),
        ("'Sales Q1'!", Named::Edited),
        ("'sales q1'!", Named::Edited),
        ("'Sales Q1' ! ", Named::Edited),
        ("'Sales Q1'!\n", Named::Edited),
        ("'Sales Q2'!", Named::Other),
        ("'Q1 it''s A5'!", Named::Other),
        ("'''A5'''!", Named::Other),
        ("'A1'!", Named::Other),
        ("'A1 \"B2'!", Named::Other),
        ("Q1!", Named::Other),
        ("Q1 !", Named::Other),
        ("Data.A1!", Named::Other),
        ("\u{d55c}\u{ae00}Q1!", Named::Other),
        ("e\u{301}!", Named::Other),
        ("[1]Oth!", Named::Other),
        ("[Book A1.xlsx]Data!", Named::Other),
        ("'[Book A1.xlsx]Sales Q1'!", Named::Other),
        ("Jan:Dec!", Named::Several),
        ("'Sales Q1:Sales Q2'!", Named::Several),
        ("'Sales Q1':'Sales Q2'!", Named::Other),
        ("[1]Jan:Dec!", Named::Several),
        ("'C:\\A1\\[B1.xlsx]Sales Q1'!", Named::Several),
        ("#REF!", Named::Several),
    ];

    /// A generated formula: text, and references with the sheets they name.
    enum Piece {
        Text(&'static str),
        Reference(&'static str, Named, RefArea, &'static str),
    }

    /// Random numbers with a fixed seed (SplitMix64).
    struct Rng(u64);

    impl Rng {
        fn below(&mut self, bound: usize) -> usize {
            self.0 = self.0.wrapping_add(0x9E37_79B9_7F4A_7C15);
            let mut z = self.0;
            z = (z ^ (z >> 30)).wrapping_mul(0xBF58_476D_1CE4_E5B9);
            z = (z ^ (z >> 27)).wrapping_mul(0x94D0_49BB_1331_11EB);
            ((z ^ (z >> 31)) % bound as u64) as usize
        }

        fn area(&mut self) -> RefArea {
            let kind = self.below(4);
            let mut endpoint = || RefEndpoint {
                col: (kind != 2).then(|| 1 + self.below(9) as u32),
                row: (kind != 3).then(|| 1 + self.below(9) as u32),
                abs_col: kind != 2 && self.below(3) == 0,
                abs_row: kind != 3 && self.below(3) == 0,
            };
            RefArea {
                start: endpoint(),
                end: (kind > 0).then(endpoint),
            }
        }

        fn formula(&mut self) -> Vec<Piece> {
            const JOINTS: [&str; 6] = [":", ":", ":", ":", " : ", ":\n"];
            const BETWEEN: [&str; 7] = ["+", "*", "&", " - ", "\n=", "+-", "<>"];
            let mut pieces = Vec::new();
            for index in 0..2 + self.below(4) {
                if index > 0 {
                    pieces.push(Piece::Text(BETWEEN[self.below(BETWEEN.len())]));
                }
                if self.below(2) == 0 {
                    pieces.push(Piece::Text(NO_REFERENCE[self.below(NO_REFERENCE.len())]));
                    continue;
                }
                let is_argument = self.below(3) == 0;
                pieces.extend(is_argument.then_some(Piece::Text("ATAN2(1,")));
                let (prefix, named) = PREFIXES[self.below(PREFIXES.len())];
                let mut joint = JOINTS[self.below(JOINTS.len())];
                let area = self.area();
                if area.start.col.is_none() || area.start.row.is_none() {
                    joint = ":";
                }
                pieces.push(Piece::Reference(prefix, named, area, joint));
                pieces.extend(is_argument.then_some(Piece::Text(")")));
            }
            pieces
        }
    }

    /// The text of `formula` after `edit` of its references.
    fn text_of(formula: &[Piece], edit: impl Fn(Named, &RefArea) -> RefEdit) -> String {
        let mut text = String::new();
        for piece in formula {
            match piece {
                Piece::Text(part) => text.push_str(part),
                Piece::Reference(prefix, named, area, joint) => {
                    text.push_str(prefix);
                    text.push_str(&match edit(*named, area) {
                        RefEdit::Keep => format_area(area, joint).unwrap(),
                        RefEdit::Replace(area) => format_area(&area, joint).unwrap(),
                        RefEdit::Delete => "#REF!".to_string(),
                    });
                }
            }
        }
        text
    }

    /// Moves every reference of a parsed formula through `shift`. The parser
    /// stores whole rows and columns as ranges that span the grid.
    fn shift_parsed(expr: &mut Expr, shift: &impl Fn(u32, u32, bool, bool) -> (u32, u32)) {
        let moved = |cell: &mut CellReference, is_column: bool, is_row: bool| {
            let col = reference_column(&cell.col).unwrap();
            let (new_col, new_row) = shift(col, cell.row, cell.abs_col, cell.abs_row);
            if !is_row {
                cell.col = column_number_to_name(new_col).unwrap();
            }
            if !is_column {
                cell.row = new_row;
            }
        };
        match expr {
            Expr::CellRef(cell) => moved(cell, false, false),
            Expr::Range { start, end } => {
                let is_column = (start.row, end.row) == (1, MAX_ROWS);
                let is_row = start.col == "A" && end.col == "XFD";
                moved(start, is_column, is_row);
                moved(end, is_column, is_row);
            }
            Expr::SheetSpan(span) => {
                let is_column = (span.start.row, span.end.row) == (1, MAX_ROWS);
                let is_row = span.start.col == "A" && span.end.col == "XFD";
                moved(&mut span.start, is_column, is_row);
                moved(&mut span.end, is_column, is_row);
            }
            Expr::Function { args, .. } => {
                for arg in args {
                    shift_parsed(arg, shift);
                }
            }
            Expr::BinaryOp { left, right, .. } | Expr::ReferenceOp { left, right, .. } => {
                shift_parsed(left, shift);
                shift_parsed(right, shift);
            }
            Expr::UnaryOp { operand, .. } | Expr::Paren(operand) => shift_parsed(operand, shift),
            _ => {}
        }
    }

    /// Edits change the references of a formula and nothing else, whatever the
    /// names around them look like.
    #[test]
    fn edits_of_generated_formulas_change_only_references() {
        let cases = std::env::var("SHEETKIT_DIFF_CASES");
        let cases = cases.ok().and_then(|value| value.parse().ok());
        let edits = [
            StructuralShift::InsertRows { start: 3, count: 2 },
            StructuralShift::RemoveRows { start: 2, count: 3 },
            StructuralShift::InsertCols { start: 3, count: 2 },
            StructuralShift::RemoveCols { start: 2, count: 3 },
        ];
        let is_edited = |name: &str| name.eq_ignore_ascii_case("sales q1");
        let mut parsed = 0;
        for seed in 0..cases.unwrap_or(200u64) * 10 {
            let formula = Rng(seed << 32).formula();
            let text = text_of(&formula, |_, _| RefEdit::Keep);

            for edit in edits {
                for local in [true, false] {
                    let expected = text_of(&formula, |named, area| match named {
                        Named::Edited => edit.apply(area),
                        Named::Own if local => edit.apply(area),
                        _ => RefEdit::Keep,
                    });
                    let actual = shift_references_structural(&text, local, is_edited, edit);
                    assert_eq!(actual.unwrap(), expected, "{text} after {edit:?}");
                }
            }

            let copied = text_of(&formula, |named, area| {
                let insert = StructuralShift::InsertRows { start: 5, count: 1 };
                let is_target = matches!(named, Named::Own | Named::Edited);
                RefEdit::Replace(shift_area(area, |col, row, _, abs_row| {
                    let row = match (abs_row, is_target) {
                        (false, _) => row + 1,
                        (true, true) => insert.shift_index(row).unwrap(),
                        (true, false) => row,
                    };
                    (col, row)
                }))
            });
            let actual = shift_duplicated_row_references(&text, is_edited, 5);
            assert_eq!(actual.unwrap(), copied, "copy of {text}");

            let shift = move_within_grid((4, 4), (6, 1 + (seed % 9) as u32));
            let moved = text_of(&formula, |_, area| {
                RefEdit::Replace(shift_area(area, shift))
            });
            assert_eq!(shift_all_references(&text, shift).unwrap(), moved, "{text}");
            let len = shifted_cell_references_len_with_abs(&text, shift).unwrap();
            assert_eq!(len, moved.len(), "{text}");
            if let Ok(mut before) = parse_formula(&text) {
                shift_parsed(&mut before, &shift);
                assert_eq!(parse_formula(&moved).unwrap(), before, "{text}");
                parsed += 1;
            }
        }
        assert!(parsed > 100, "only {parsed} formulas were parsed");
    }

    #[test]
    fn unfinished_names_and_brackets_end_the_references() {
        let insert_row_1 = StructuralShift::InsertRows { start: 1, count: 1 };
        for (text, expected) in [
            // Nothing says where a string or a quoted name ends.
            ("A1+'Sales Q1!A1+B1", "A2+'Sales Q1!A1+B1"),
            ("A1&\"A1+B1", "A2&\"A1+B1"),
            ("A1+Rate'Q1!A1", "A2+Rate'Q1!A1"),
            // A bracket without its end is an ordinary character.
            ("A1+[A1", "A2+[A2"),
            ("Tab[Bob']+A1", "Tab[Bob']+A2"),
            ("[[A1]+A1", "[[A1]+A2"),
            // Excel quotes a sheet name that reads like a cell.
            ("A1:Data!B2", "A2:Data!B2"),
            ("$A1:'Q1 A5'!B2", "$A2:'Q1 A5'!B2"),
            ("A1:B2!C3", "A2:B2!C3"),
            ("A1:Rate", "A2:Rate"),
            ("A1#+@A1", "A2#+@A2"),
        ] {
            let edited = shift_references_structural(text, true, |_| false, insert_row_1);
            assert_eq!(edited.unwrap(), expected);
        }
    }

    #[test]
    fn apostrophe_heavy_formulas_are_rewritten_in_linear_time() {
        // The pre-fix scanner rescanned every apostrophe run to its end, so
        // each of these took hours; a linear scan takes milliseconds.
        let n = 1_000_000;
        let inputs = [
            "'".repeat(n),
            "''a".repeat(n / 3),
            format!("{}':{}", "''a".repeat(n / 6), "''b".repeat(n / 6)),
            "a:''a".repeat(n / 5),
            "'':".repeat(n / 3),
            format!("''':{}", "''a".repeat(n / 3)),
            format!("{}!{}", "'".repeat(n / 2), "A".repeat(n / 2)),
            format!("{}!LOG10{}(", "'".repeat(n / 2), " ".repeat(n / 2)),
            ("''a".repeat(50) + "':''b").repeat(n / 160),
            "'a':".repeat(n / 4),
            "a:'b'".repeat(n / 5),
            "['".repeat(n / 2),
            "[x']".repeat(n / 4),
            "[[x]".repeat(n / 4),
            "a \n!".repeat(n / 4),
        ];
        let insert_row_1 = StructuralShift::InsertRows { start: 1, count: 1 };
        let started = std::time::Instant::now();
        for text in &inputs {
            assert_eq!(&structural(text, insert_row_1), text);
            assert_eq!(
                shifted_cell_references_len_with_abs(text, |col, row, _, _| (col, row + 1))
                    .unwrap(),
                text.len()
            );
        }
        let elapsed = started.elapsed();
        assert!(
            elapsed < std::time::Duration::from_secs(60),
            "rewriting took {elapsed:?}"
        );
    }
}
