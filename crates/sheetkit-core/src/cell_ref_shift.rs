use crate::error::{Error, Result};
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

    /// Shift a cell position, or return `None` when the cell was removed.
    pub(crate) fn shift_cell(self, col: u32, row: u32) -> Option<(u32, u32)> {
        if self.is_row_axis() {
            self.shift_index(row).map(|row| (col, row))
        } else {
            self.shift_index(col).map(|col| (col, row))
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

    /// The error for a stored `area` that an insertion pushes off the grid. It
    /// names the row or column where the area would have started.
    fn off_grid_error(self, area: &RefArea) -> Error {
        let start = |of: fn(&RefEndpoint) -> Option<u32>| {
            let first = area.end.iter().chain([&area.start]).filter_map(of).min();
            first.and_then(|first| self.shift_index(first)).unwrap_or(0)
        };
        if self.is_row_axis() {
            Error::InvalidRowNumber(start(|endpoint| endpoint.row))
        } else {
            Error::InvalidColumnNumber(start(|endpoint| endpoint.col))
        }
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

#[derive(Debug, Clone)]
struct ParsedReference {
    ref_start: usize,
    end: usize,
    area: RefArea,
    qualified_sheet: Option<String>,
}

fn is_ref_start_boundary(s: &str, index: usize) -> bool {
    s[..index]
        .chars()
        .next_back()
        .is_none_or(|ch| !is_unquoted_sheet_name_char(ch))
}

fn is_ref_end_boundary(s: &str, index: usize) -> bool {
    s[index..]
        .chars()
        .next()
        .is_none_or(|ch| !is_unquoted_sheet_name_char(ch))
}

fn unquoted_sheet_name_end(s: &str, start: usize) -> usize {
    let mut end = start;
    for ch in s[start..].chars() {
        if !is_unquoted_sheet_name_char(ch) {
            break;
        }
        end += ch.len_utf8();
    }
    end
}

fn is_function_call_at(s: &str, index: usize) -> bool {
    let bytes = s.as_bytes();
    let mut next = index;
    while next < bytes.len() && bytes[next].is_ascii_whitespace() {
        next += 1;
    }
    next < bytes.len() && bytes[next] == b'('
}

fn parse_cell_ref_at(s: &str, start: usize) -> Option<ParsedCellRef> {
    let bytes = s.as_bytes();
    let len = bytes.len();
    if start >= len {
        return None;
    }

    if !is_ref_start_boundary(s, start) {
        return None;
    }

    let mut i = start;
    let abs_col = if bytes[i] == b'$' {
        i += 1;
        true
    } else {
        false
    };

    let col_start = i;
    while i < len && bytes[i].is_ascii_alphabetic() {
        i += 1;
    }
    let col_len = i.saturating_sub(col_start);
    if !(1..=3).contains(&col_len) {
        return None;
    }

    let abs_row = if i < len && bytes[i] == b'$' {
        i += 1;
        true
    } else {
        false
    };

    let row_start = i;
    while i < len && bytes[i].is_ascii_digit() {
        i += 1;
    }
    if row_start == i {
        return None;
    }

    // Ignore sheet names like "Sheet1!A1" when scanning at "Sheet1".
    if i < len && bytes[i] == b'!' {
        return None;
    }

    if !is_ref_end_boundary(s, i) {
        return None;
    }

    // A token such as LOG10 is a function name when it is immediately called,
    // not a cell reference.
    if is_function_call_at(s, i) {
        return None;
    }

    let col = reference_column(&s[col_start..col_start + col_len])?;
    let row = reference_row(&s[row_start..i])?;

    Some(ParsedCellRef {
        end: i,
        abs_col,
        abs_row,
        col,
        row,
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

/// Parse a whole-row (`1:3`) or whole-column (`A:C`) range at `start`.
fn parse_line_range_at(s: &str, start: usize) -> Option<(RefArea, usize)> {
    // A `$` directly before `start` belongs to a token that failed to parse.
    if s[..start].ends_with('$') {
        return None;
    }
    let parsers: [EndpointParser; 2] = [parse_col_endpoint_at, parse_row_endpoint_at];
    for parse in parsers {
        let Some((first_end, first)) = parse(s, start) else {
            continue;
        };
        if s.as_bytes().get(first_end) != Some(&b':') {
            continue;
        }
        let Some((end, second)) = parse(s, first_end + 1) else {
            continue;
        };
        if !is_ref_end_boundary(s, end)
            || s.as_bytes().get(end) == Some(&b'!')
            || is_function_call_at(s, end)
        {
            continue;
        }
        return Some((
            RefArea {
                start: first,
                end: Some(second),
            },
            end,
        ));
    }
    None
}

/// Parse a cell, cell range, or whole-row/column range at `start`.
fn parse_area_at(s: &str, start: usize) -> Option<(RefArea, usize)> {
    if start >= s.len() || !is_ref_start_boundary(s, start) {
        return None;
    }
    if let Some(first) = parse_cell_ref_at(s, start) {
        if s.as_bytes().get(first.end) == Some(&b':') {
            if let Some(second) = parse_cell_ref_at(s, first.end + 1) {
                return Some((
                    RefArea {
                        start: cell_endpoint(&first),
                        end: Some(cell_endpoint(&second)),
                    },
                    second.end,
                ));
            }
        }
        return Some((
            RefArea {
                start: cell_endpoint(&first),
                end: None,
            },
            first.end,
        ));
    }
    parse_line_range_at(s, start)
}

/// Returns the index of the first byte at or after `start` that is not an
/// apostrophe.
fn quote_run_end(bytes: &[u8], start: usize) -> usize {
    let mut end = start;
    while bytes.get(end) == Some(&b'\'') {
        end += 1;
    }
    end
}

/// Remembers where a closing-quote scan ended so that repeated scans over the
/// same text segment cost O(1).
///
/// Inside a quoted name, `''` is an escaped apostrophe and a lone `'` closes
/// the name. A scan that starts outside an apostrophe run therefore skips
/// every even-length run and closes at the end of the first odd-length run.
/// The memo records the segment `lo..=hi` that one scan crossed, up to the
/// closing run or the end of the text: every later scan that starts inside
/// it closes at the same place.
#[derive(Default)]
struct QuoteCloseMemo {
    span: Option<(usize, usize, Option<usize>)>,
}

impl QuoteCloseMemo {
    /// Returns the index just past the apostrophe that closes a quoted name
    /// whose scan continues at `from`, or `None` when the name never closes.
    /// `from` must not lie inside an apostrophe run.
    fn close_from(&mut self, bytes: &[u8], from: usize) -> Option<usize> {
        if let Some((lo, hi, close)) = self.span {
            if (lo..=hi).contains(&from) {
                return close;
            }
        }
        let mut i = from;
        let (hi, close) = loop {
            let Some(offset) = bytes[i..].iter().position(|&b| b == b'\'') else {
                break (bytes.len(), None);
            };
            let run_start = i + offset;
            if let Some((lo, hi, close)) = self.span {
                if (lo..=hi).contains(&run_start) {
                    break (hi, close);
                }
            }
            let run_end = quote_run_end(bytes, run_start);
            if !(run_end - run_start).is_multiple_of(2) {
                break (run_start, Some(run_end));
            }
            i = run_end;
        };
        self.span = Some((from, hi, close));
        close
    }
}

/// Returns the index just past the closing apostrophe of the quoted name
/// opened at `start`, or `None` when the name never closes.
fn quoted_sheet_end(bytes: &[u8], start: usize, memo: &mut QuoteCloseMemo) -> Option<usize> {
    let run_end = quote_run_end(bytes, start);
    // After the opening quote, the rest of the run pairs up as escapes; an
    // odd remainder leaves the last apostrophe of the run to close the name.
    if (run_end - start).is_multiple_of(2) {
        Some(run_end)
    } else {
        memo.close_from(bytes, run_end)
    }
}

/// Parse the second sheet and the area of a 3-D reference whose second sheet
/// name starts at `start`, and return the end of the reference.
fn second_sheet_area_end(text: &str, start: usize, memo: &mut QuoteCloseMemo) -> Option<usize> {
    let bytes = text.as_bytes();
    let sheet_end = if bytes.get(start) == Some(&b'\'') {
        quoted_sheet_end(bytes, start, memo)?
    } else {
        let end = unquoted_sheet_name_end(text, start);
        (end > start).then_some(end)?
    };
    if bytes.get(sheet_end) != Some(&b'!') {
        return None;
    }
    parse_area_at(text, sheet_end + 1).map(|(_, end)| end)
}

/// What follows the closing quote of a quoted sheet name. It depends only on
/// the closing position, so it is computed once per position.
#[derive(Debug, Clone, Copy, Default)]
struct AfterQuotedName {
    /// `!` and an area follow: the area and its end.
    area: Option<(RefArea, usize)>,
    /// `:`, a second sheet, `!`, and an area follow: the end of the 3-D
    /// reference.
    three_dimensional_end: Option<usize>,
}

fn after_quoted_name(text: &str, close: usize, memo: &mut QuoteCloseMemo) -> AfterQuotedName {
    match text.as_bytes().get(close) {
        Some(b'!') => AfterQuotedName {
            area: parse_area_at(text, close + 1),
            three_dimensional_end: None,
        },
        Some(b':') => AfterQuotedName {
            area: None,
            three_dimensional_end: second_sheet_area_end(text, close + 1, memo),
        },
        _ => AfterQuotedName::default(),
    }
}

/// How a reference that starts with an apostrophe resolves.
enum QuotedToken {
    /// A 3-D reference that is copied verbatim up to the given end.
    ThreeDimensional(usize),
    /// A reference qualified by a quoted sheet name.
    Qualified(ParsedReference),
    /// No reference starts here; `run_end` ends the apostrophe run.
    NotReference { run_end: usize },
}

/// Per-formula state that keeps the resolution of quoted sheet names linear in
/// the formula length.
///
/// Every lookup is memoized against the positions the scanner visits in
/// increasing order, so text that never forms a reference, such as a long run
/// of apostrophes, is examined a bounded number of times.
#[derive(Default)]
struct QuoteScanner {
    /// Closing-quote scans that continue from the run being scanned.
    near: QuoteCloseMemo,
    /// Closing-quote scans behind a quoted name that closed in a later run.
    far: QuoteCloseMemo,
    /// `(from, index)`: the first `:` at or after `from` is at `index`
    /// (the text length when there is none).
    next_colon: Option<(usize, usize)>,
    /// Suffix of the last name that closed inside its own apostrophe run.
    run_close: Option<(usize, AfterQuotedName)>,
    /// Suffix of the last name that closed after its own apostrophe run.
    later_close: Option<(usize, AfterQuotedName)>,
    /// The last apostrophe at a reference start that formed no reference.
    failed_quote: Option<usize>,
}

impl QuoteScanner {
    fn has_colon(&mut self, bytes: &[u8], from: usize, limit: usize) -> bool {
        let index = match self.next_colon {
            Some((lo, index)) if (lo..=index).contains(&from) => index,
            _ => {
                let index = bytes[from..]
                    .iter()
                    .position(|&b| b == b':')
                    .map_or(bytes.len(), |offset| from + offset);
                self.next_colon = Some((from, index));
                index
            }
        };
        index < limit
    }

    /// Resolve the reference that starts with the apostrophe at `start`,
    /// which must be a reference start boundary.
    fn resolve(&mut self, text: &str, start: usize) -> QuotedToken {
        let bytes = text.as_bytes();
        let run_end = quote_run_end(bytes, start);
        let closes_in_run = (run_end - start).is_multiple_of(2);
        let close = if closes_in_run {
            Some(run_end)
        } else {
            self.near.close_from(bytes, run_end)
        };
        let Some(close) = close else {
            return QuotedToken::NotReference { run_end };
        };
        let (slot, memo) = if closes_in_run {
            (&mut self.run_close, &mut self.near)
        } else {
            (&mut self.later_close, &mut self.far)
        };
        let after = match *slot {
            Some((at, after)) if at == close => after,
            _ => {
                let after = after_quoted_name(text, close, memo);
                *slot = Some((close, after));
                after
            }
        };
        if let Some((_, end)) = after.area {
            // A quoted name such as 'Sheet1:Sheet3' spans several sheets.
            if self.has_colon(bytes, start + 1, close - 1) {
                return QuotedToken::ThreeDimensional(end);
            }
        }
        if let Some(end) = after.three_dimensional_end {
            return QuotedToken::ThreeDimensional(end);
        }
        match after.area {
            Some((area, end)) => QuotedToken::Qualified(ParsedReference {
                ref_start: close + 1,
                end,
                area,
                qualified_sheet: Some(text[start + 1..close - 1].replace("''", "'")),
            }),
            None => QuotedToken::NotReference { run_end },
        }
    }
}

fn parse_qualified_ref_at(s: &str, start: usize) -> Option<ParsedReference> {
    let bytes = s.as_bytes();
    if start >= bytes.len() || !is_ref_start_boundary(s, start) {
        return None;
    }

    // Quoted sheet names are resolved by `QuoteScanner`.
    let sheet_end = unquoted_sheet_name_end(s, start);
    if sheet_end == start || bytes.get(sheet_end) != Some(&b'!') {
        return None;
    }
    let (sheet_name, ref_start) = (s[start..sheet_end].to_string(), sheet_end + 1);

    let (area, end) = parse_area_at(s, ref_start)?;
    Some(ParsedReference {
        ref_start,
        end,
        area,
        qualified_sheet: Some(sheet_name),
    })
}

fn parse_external_qualified_ref_at(s: &str, start: usize) -> Option<ParsedReference> {
    let bytes = s.as_bytes();
    if bytes.get(start) != Some(&b'[') || !is_ref_start_boundary(s, start) {
        return None;
    }

    let book_end = start + 1 + s[start + 1..].find(']')?;
    let sheet_start = book_end + 1;
    let sheet_end = unquoted_sheet_name_end(s, sheet_start);
    if sheet_end == sheet_start || bytes.get(sheet_end) != Some(&b'!') {
        return None;
    }

    let ref_start = sheet_end + 1;
    let (area, end) = parse_area_at(s, ref_start)?;
    Some(ParsedReference {
        ref_start,
        end,
        area,
        qualified_sheet: Some(s[start..sheet_end].to_string()),
    })
}

fn parse_reference_at(s: &str, start: usize) -> Option<ParsedReference> {
    parse_external_qualified_ref_at(s, start)
        .or_else(|| parse_qualified_ref_at(s, start))
        .or_else(|| {
            parse_area_at(s, start).map(|(area, end)| ParsedReference {
                ref_start: start,
                end,
                area,
                qualified_sheet: None,
            })
        })
}

/// Return the end of a 3-D reference whose first sheet name is unquoted and
/// starts at `start`. Quoted first sheets are resolved by `QuoteScanner`.
fn end_of_three_dimensional_reference(
    text: &str,
    start: usize,
    memo: &mut QuoteCloseMemo,
) -> Option<usize> {
    if !is_ref_start_boundary(text, start) {
        return None;
    }
    let first_sheet_end = unquoted_sheet_name_end(text, start);
    if first_sheet_end == start || text.as_bytes().get(first_sheet_end) != Some(&b':') {
        return None;
    }
    second_sheet_area_end(text, first_sheet_end + 1, memo)
}

fn end_of_bracketed_reference(text: &str, start: usize) -> Option<usize> {
    if text.as_bytes().get(start) != Some(&b'[') {
        return None;
    }
    text[start + 1..].find(']').map(|offset| start + offset + 2)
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

fn format_area(area: &RefArea) -> Result<String> {
    let mut out = String::new();
    format_endpoint(&area.start, &mut out)?;
    if let Some(end) = &area.end {
        out.push(':');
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

/// Scan formula text and rewrite every reference token through `edit`.
///
/// String literals, structured references, and 3-D references are copied
/// verbatim. `edit` receives the unquoted sheet qualifier, if any.
///
/// The scan is linear in the length of `text`: quoted sheet names are
/// resolved through a [`QuoteScanner`] instead of being rescanned from every
/// apostrophe.
fn rewrite_references<S, C>(text: &str, sink: &mut S, mut edit: C) -> Result<()>
where
    S: RefSink,
    C: FnMut(Option<&str>, &RefArea) -> Result<RefEdit>,
{
    let mut i = 0usize;
    let bytes = text.as_bytes();
    let last_closing_bracket = text.rfind(']');
    let mut quotes = QuoteScanner::default();

    while i < bytes.len() {
        if bytes[i] == b'"' {
            let end = end_of_string_literal(text, i);
            sink.emit(&text[i..end])?;
            i = end;
        } else if bytes[i] == b'\'' && is_ref_start_boundary(text, i) {
            match quotes.resolve(text, i) {
                QuotedToken::ThreeDimensional(end) => {
                    sink.emit(&text[i..end])?;
                    i = end;
                }
                QuotedToken::Qualified(parsed) => {
                    i = emit_reference(text, i, &parsed, sink, &mut edit)?;
                }
                QuotedToken::NotReference { run_end } => {
                    // Within one apostrophe run, a quote resolves like the
                    // quote two positions before it. Once two neighbours
                    // form no reference, the rest of the run forms none.
                    let end = if i > 0 && quotes.failed_quote == Some(i - 1) {
                        run_end
                    } else {
                        i + 1
                    };
                    quotes.failed_quote = Some(i);
                    sink.emit(&text[i..end])?;
                    i = end;
                }
            }
        } else if let Some(end) = end_of_three_dimensional_reference(text, i, &mut quotes.near) {
            sink.emit(&text[i..end])?;
            i = end;
        } else if bytes[i] == b'[' && last_closing_bracket.is_none_or(|end| end < i) {
            sink.emit("[")?;
            i += 1;
        } else if let Some(parsed) = parse_reference_at(text, i) {
            i = emit_reference(text, i, &parsed, sink, &mut edit)?;
        } else if let Some(end) = end_of_bracketed_reference(text, i) {
            sink.emit(&text[i..end])?;
            i = end;
        } else {
            let ch = text[i..]
                .chars()
                .next()
                .expect("index must remain on a UTF-8 boundary");
            sink.emit(&text[i..i + ch.len_utf8()])?;
            i += ch.len_utf8();
        }
    }

    Ok(())
}

/// Emit the reference parsed at `start` through `edit` and return its end.
fn emit_reference<S, C>(
    text: &str,
    start: usize,
    parsed: &ParsedReference,
    sink: &mut S,
    edit: &mut C,
) -> Result<usize>
where
    S: RefSink,
    C: FnMut(Option<&str>, &RefArea) -> Result<RefEdit>,
{
    sink.emit(&text[start..parsed.ref_start])?;
    match edit(parsed.qualified_sheet.as_deref(), &parsed.area)? {
        RefEdit::Keep => sink.emit(&text[parsed.ref_start..parsed.end])?,
        RefEdit::Replace(area) => sink.emit(&format_area(&area)?)?,
        RefEdit::Delete => sink.emit("#REF!")?,
    }
    Ok(parsed.end)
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

/// Adapt a per-cell callback to [`rewrite_references`]. Whole-row and
/// whole-column references have no cell coordinates and are kept verbatim.
/// With `clamp_ranges`, a range that the callback extends past the grid is
/// pinned to its edge; without it, that is an error, as it is for a cell.
fn cell_callback_edit<F, P>(
    shift_local: bool,
    shift_qualified_sheet: P,
    shift_cell: F,
    clamp_ranges: bool,
) -> impl FnMut(Option<&str>, &RefArea) -> Result<RefEdit>
where
    F: Fn(u32, u32, bool, bool) -> (u32, u32) + Copy,
    P: Fn(&str) -> bool + Copy,
{
    move |sheet, area| {
        if !sheet.map_or(shift_local, shift_qualified_sheet) {
            return Ok(RefEdit::Keep);
        }
        let shift = |endpoint: RefEndpoint| -> Option<RefEndpoint> {
            let (col, row) = (endpoint.col?, endpoint.row?);
            let (col, row) = shift_cell(col, row, endpoint.abs_col, endpoint.abs_row);
            Some(RefEndpoint {
                col: Some(col),
                row: Some(row),
                ..endpoint
            })
        };
        let Some(mut start) = shift(area.start) else {
            return Ok(RefEdit::Keep);
        };
        let end = match area.end {
            Some(end) => match shift(end) {
                Some(mut end) => {
                    if clamp_ranges {
                        clamp_range_to_grid(&mut start, &mut end);
                    }
                    Some(end)
                }
                None => return Ok(RefEdit::Keep),
            },
            None => None,
        };
        Ok(RefEdit::Replace(RefArea { start, end }))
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

/// Shifts cell references after the caller has admitted the exact output size.
pub(crate) fn shift_cell_references_with_abs_preallocated<F>(
    text: &str,
    output_len: usize,
    shift_cell: F,
) -> Result<String>
where
    F: Fn(u32, u32, bool, bool) -> (u32, u32) + Copy,
{
    let shifted = shift_cell_references_with_abs_and_scope_capacity(
        text,
        true,
        |_| true,
        output_len,
        shift_cell,
        false,
    )?;
    debug_assert_eq!(shifted.len(), output_len);
    Ok(shifted)
}

/// Returns the exact byte length of a shifted formula without allocating the
/// proportional output string.
pub(crate) fn shifted_cell_references_len_with_abs<F>(text: &str, shift_cell: F) -> Result<usize>
where
    F: Fn(u32, u32, bool, bool) -> (u32, u32) + Copy,
{
    let mut sink = LenSink(0);
    rewrite_references(
        text,
        &mut sink,
        cell_callback_edit(true, |_| true, shift_cell, false),
    )?;
    Ok(sink.0)
}

/// Shift references selected independently by their local or qualified scope.
///
/// Qualified sheet names are unquoted before they are passed to the predicate;
/// escaped apostrophes are restored to a single apostrophe.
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
    shift_cell_references_with_abs_and_scope_capacity(
        text,
        shift_local,
        shift_qualified_sheet,
        text.len(),
        shift_cell,
        true,
    )
}

fn shift_cell_references_with_abs_and_scope_capacity<F, P>(
    text: &str,
    shift_local: bool,
    shift_qualified_sheet: P,
    output_len: usize,
    shift_cell: F,
    clamp_ranges: bool,
) -> Result<String>
where
    F: Fn(u32, u32, bool, bool) -> (u32, u32) + Copy,
    P: Fn(&str) -> bool + Copy,
{
    let mut out = String::new();
    out.try_reserve_exact(output_len)
        .map_err(|_| Error::Internal("shifted formula allocation failed".to_string()))?;
    rewrite_references(
        text,
        &mut out,
        cell_callback_edit(shift_local, shift_qualified_sheet, shift_cell, clamp_ranges),
    )?;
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
    let mut out = String::new();
    out.try_reserve_exact(text.len())
        .map_err(|_| Error::Internal("shifted formula allocation failed".to_string()))?;
    rewrite_references(text, &mut out, |sheet, area| {
        if sheet.map_or(shift_local, shift_qualified_sheet) {
            Ok(edit.apply(area))
        } else {
            Ok(RefEdit::Keep)
        }
    })?;
    Ok(out)
}

/// Apply a structural edit to a space-separated sqref list.
///
/// Entries fully inside a removed band are dropped and partially covered
/// entries shrink. Returns `None` when every entry was removed. Tokens that
/// are not plain references are preserved verbatim.
///
/// # Errors
///
/// The entries address stored data, so an insertion that pushes a whole entry
/// off the grid is an error. An entry that only ends past the grid is cut at
/// its edge.
pub(crate) fn shift_sqref_structural(sqref: &str, edit: StructuralShift) -> Result<Option<String>> {
    let mut kept = Vec::new();
    let mut saw_entry = false;
    for piece in sqref.split_whitespace() {
        saw_entry = true;
        match parse_area_at(piece, 0) {
            Some((area, end)) if end == piece.len() => match edit.apply(&area) {
                RefEdit::Delete if !edit.is_removal() => {
                    return Err(edit.off_grid_error(&area));
                }
                RefEdit::Delete => {}
                RefEdit::Keep => kept.push(piece.to_string()),
                RefEdit::Replace(area) => kept.push(format_area(&area)?),
            },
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
        Some((area, end)) if end == reference.len() => match area.end {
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
    let mut out = String::new();
    out.try_reserve_exact(text.len())
        .map_err(|_| Error::Internal("shifted formula allocation failed".to_string()))?;
    rewrite_references(text, &mut out, |sheet, area| {
        let on_target = sheet.is_none_or(is_target_sheet);
        let shift = |endpoint: RefEndpoint| -> RefEndpoint {
            let Some(row) = endpoint.row else {
                return endpoint;
            };
            let row = if !endpoint.abs_row {
                row.saturating_add(1)
            } else if on_target {
                insertion.shift_index(row).unwrap_or(row)
            } else {
                row
            };
            RefEndpoint {
                row: Some(row),
                ..endpoint
            }
        };
        let mut start = shift(area.start);
        let mut end = area.end.map(shift);
        if let Some(end) = &mut end {
            clamp_range_to_grid(&mut start, end);
        }
        // Clamping leaves a row past the grid only when the whole area is.
        if start.row.is_some_and(|row| row > MAX_ROWS) {
            return Ok(RefEdit::Delete);
        }
        Ok(RefEdit::Replace(RefArea { start, end }))
    })?;
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::*;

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
    fn test_shift_cell_refs_skips_quoted_and_mixed_three_dimensional_references() {
        let shifted = shift_cell_references_with_abs(
            "'Sheet One':'Sheet Three'!A1+Sheet1:'Sheet Three'!B2+'Sheet One:Sheet Three'!C3+A1",
            |col, row, _, _| (col + 1, row + 1),
        )
        .unwrap();
        assert_eq!(
            shifted,
            "'Sheet One':'Sheet Three'!A1+Sheet1:'Sheet Three'!B2+'Sheet One:Sheet Three'!C3+B2"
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
    fn cell_callback_api_keeps_whole_line_references_verbatim() {
        let shifted = shift_cell_references_with_abs("SUM(A:A)+SUM(1:1)+B2", |col, row, _, _| {
            (col + 1, row + 1)
        })
        .unwrap();
        assert_eq!(shifted, "SUM(A:A)+SUM(1:1)+C3");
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
            "A$10+A10+Sheet1!A$10+Other!A$10+A$2+A2+$5:$5+B:B",
            |sheet| sheet == "sheet1" || sheet == "Sheet1",
            6,
        )
        .unwrap();
        assert_eq!(shifted, "A$11+A11+Sheet1!A$11+Other!A$10+A$2+A3+$5:$5+B:B");
    }

    #[test]
    fn quoted_names_resolve_from_every_apostrophe_start() {
        let insert_row_1 = StructuralShift::InsertRows { start: 1, count: 1 };
        let cases = [
            ("''''!A1", "''''!A2"),
            ("'''a'''!A1", "'''a'''!A2"),
            ("''Sheet'!A1", "''Sheet'!A2"),
            ("'unterminated!A1", "'unterminated!A2"),
            ("'a:b'!A1+B1", "'a:b'!A1+B2"),
            ("'a':'b''c'!A1+B1", "'a':'b''c'!A1+B2"),
            ("a:''''!A1+B1", "a:''''!A1+B2"),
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
            format!("{}!A1{}(", "'".repeat(n / 2), " ".repeat(n / 2)),
            ("''a".repeat(50) + "':''b").repeat(n / 160),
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
