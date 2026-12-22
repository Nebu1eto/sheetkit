//! Row operations for worksheet manipulation.
//!
//! All functions operate directly on a [`WorksheetXml`] structure, keeping the
//! business logic decoupled from the [`Workbook`](crate::workbook::Workbook)
//! wrapper.

use std::borrow::Cow;

use sheetkit_xml::worksheet::{CellTypeTag, Row, WorksheetXml};

use crate::cell::CellValue;
use crate::date_serial::{DateSerials, DateSystem};
use crate::error::{Error, Result};
use crate::raw_transfer::SharedFollowers;
use crate::sst::SharedStringTable;
use crate::traversal::{check_limit, TraversalLimits};
use crate::utils::cell_ref::{cell_name_to_coordinates, compact_cell_ref};
use crate::utils::constants::{MAX_COLUMNS, MAX_ROWS, MAX_ROW_HEIGHT};

/// Get all rows with their data from a worksheet.
///
/// Returns a Vec of `(row_number, Vec<(column_number, CellValue)>)` tuples.
/// Column numbers are 1-based (A=1, B=2, ...). Only rows that contain at
/// least one cell are included (sparse).
///
/// `style_is_date` is a per-style-index flag (from
/// [`crate::style::compute_style_is_date`]) that marks which styles carry
/// a date number format. Pass an empty slice to skip date promotion, or
/// the workbook's precomputed lookup to have `t="n"` cells with a date
/// format returned as [`CellValue::Date`]. Stored serials are read in the
/// 1900 date system; [`Workbook::get_rows`](crate::workbook::Workbook::get_rows)
/// uses the system of the workbook.
#[allow(clippy::type_complexity)]
pub fn get_rows(
    ws: &WorksheetXml,
    sst: &SharedStringTable,
    style_is_date: &[bool],
) -> Result<Vec<(u32, Vec<(u32, CellValue)>)>> {
    get_rows_with_limits(ws, sst, style_is_date, TraversalLimits::default())
}

/// Gets sparse rows while bounding counts and retained cloned values.
#[allow(clippy::type_complexity)]
pub fn get_rows_with_limits(
    ws: &WorksheetXml,
    sst: &SharedStringTable,
    style_is_date: &[bool],
    limits: TraversalLimits,
) -> Result<Vec<(u32, Vec<(u32, CellValue)>)>> {
    rows_with_dates(ws, sst, DateCells::in_1900(style_is_date), limits)
}

/// How a read finds the date cells of a workbook and reports their serials.
#[derive(Debug, Clone, Copy)]
pub(crate) struct DateCells<'a> {
    /// Whether each style has a date number format, by style index. Styles
    /// past the end have none.
    pub(crate) style_is_date: &'a [bool],
    /// The system of the serials that the cells store.
    pub(crate) system: DateSystem,
}

impl<'a> DateCells<'a> {
    /// The dates of a worksheet read on its own, in the 1900 system.
    pub(crate) fn in_1900(style_is_date: &'a [bool]) -> Self {
        Self {
            style_is_date,
            system: DateSystem::V1900,
        }
    }

    /// Whether the style with the index `style` has a date number format.
    #[inline]
    pub(crate) fn is_date_style(&self, style: Option<u32>) -> bool {
        style
            .and_then(|idx| self.style_is_date.get(idx as usize).copied())
            .unwrap_or(false)
    }

    /// The serials that public reads return.
    #[inline]
    pub(crate) fn serials(&self) -> DateSerials {
        DateSerials::Api(self.system)
    }
}

/// [`get_rows_with_limits`] with the date cells of a workbook.
#[allow(clippy::type_complexity)]
pub(crate) fn rows_with_dates(
    ws: &WorksheetXml,
    sst: &SharedStringTable,
    dates: DateCells<'_>,
    limits: TraversalLimits,
) -> Result<Vec<(u32, Vec<(u32, CellValue)>)>> {
    let mut row_count = 0u64;
    let mut column_count = 0u64;
    let mut cell_count = 0u64;
    let mut retained_bytes = 0u64;
    let mut occupied_columns = [false; MAX_COLUMNS as usize];

    for row in &ws.sheet_data.rows {
        if row.cells.is_empty() {
            continue;
        }
        row_count = row_count.saturating_add(1);
        check_limit(
            crate::resource::ResourceDimension::RowCount,
            limits.max_rows(),
            row_count,
        )?;
        retained_bytes = retained_bytes.saturating_add(
            u64::try_from(std::mem::size_of::<(u32, Vec<(u32, CellValue)>)>()).unwrap_or(u64::MAX),
        );

        for cell in &row.cells {
            let col_num = if cell.col > 0 {
                cell.col
            } else {
                cell_name_to_coordinates(cell.r.as_str())?.0
            };
            if col_num == 0 || col_num > MAX_COLUMNS {
                return Err(Error::InvalidColumnNumber(col_num));
            }
            let column_slot = usize::try_from(col_num - 1)
                .map_err(|_| Error::Internal("column index is not addressable".to_string()))?;
            if !occupied_columns[column_slot] {
                occupied_columns[column_slot] = true;
                column_count = column_count.saturating_add(1);
                check_limit(
                    crate::resource::ResourceDimension::ColumnCount,
                    limits.max_columns(),
                    column_count,
                )?;
            }
            cell_count = cell_count.saturating_add(1);
            check_limit(
                crate::resource::ResourceDimension::CellCount,
                limits.max_cells(),
                cell_count,
            )?;
            retained_bytes = retained_bytes
                .saturating_add(
                    u64::try_from(std::mem::size_of::<(u32, CellValue)>()).unwrap_or(u64::MAX),
                )
                .saturating_add(cell_cloned_payload_bytes(cell, sst));
            check_limit(
                crate::resource::ResourceDimension::RetainedBytes,
                limits.max_output_bytes(),
                retained_bytes,
            )?;
        }
    }

    let mut result = Vec::new();
    result
        .try_reserve_exact(
            usize::try_from(row_count)
                .map_err(|_| Error::Internal("row result size is not addressable".to_string()))?,
        )
        .map_err(|_| Error::Internal("row result allocation failed".to_string()))?;

    let mut followers = SharedFollowers::new(ws, limits, retained_bytes, None)?;
    for row in &ws.sheet_data.rows {
        if row.cells.is_empty() {
            continue;
        }

        let mut cells = Vec::new();
        cells
            .try_reserve_exact(row.cells.len())
            .map_err(|_| Error::Internal("cell result allocation failed".to_string()))?;
        for cell in &row.cells {
            let col_num = if cell.col > 0 {
                cell.col
            } else {
                cell_name_to_coordinates(cell.r.as_str())?.0
            };
            let mut value = resolve_with_dates(cell, sst, dates)?;
            followers.resolve(&mut value, cell)?;
            cells.push((col_num, value));
        }

        result.push((row.r, cells));
    }

    Ok(result)
}

pub(crate) fn cell_cloned_payload_bytes(
    cell: &sheetkit_xml::worksheet::Cell,
    sst: &SharedStringTable,
) -> u64 {
    let mut bytes = cell
        .f
        .as_ref()
        .and_then(|formula| formula.value.as_ref())
        .map_or(0u64, |value| u64::try_from(value.len()).unwrap_or(u64::MAX));
    if cell.f.is_some() {
        bytes = bytes
            .saturating_add(u64::try_from(std::mem::size_of::<CellValue>()).unwrap_or(u64::MAX));
    }
    let value_bytes = match (cell.t, cell.v.as_deref()) {
        (CellTypeTag::SharedString, Some(index)) => index
            .parse::<usize>()
            .ok()
            .and_then(|index| sst.get(index))
            .map_or(0u64, |value| u64::try_from(value.len()).unwrap_or(u64::MAX)),
        (CellTypeTag::FormulaString | CellTypeTag::Error, Some(value)) => {
            u64::try_from(value.len()).unwrap_or(u64::MAX)
        }
        (CellTypeTag::InlineString, value) => cell.is.as_deref().map_or_else(
            || value.map_or(0u64, |value| u64::try_from(value.len()).unwrap_or(u64::MAX)),
            |inline| u64::try_from(inline_string_text_len(inline)).unwrap_or(u64::MAX),
        ),
        _ => 0,
    };
    bytes.saturating_add(value_bytes)
}

/// Look up a shared string by index string. Returns `CellValue::Empty` if the
/// index is not a valid integer or the SST does not contain the entry.
///
/// Lenient form kept for API compatibility; the read paths use
/// [`try_resolve_cell_value`], which reports a malformed index as an error.
pub fn resolve_sst_value(sst: &SharedStringTable, index: &str) -> CellValue {
    match shared_string_trimmed(sst, trim_xml_whitespace(index), index) {
        Ok((_, text)) => CellValue::String(text.to_string()),
        Err(_) => CellValue::Empty,
    }
}

/// Resolve a cell's typed value from its raw XML components.
///
/// Lenient form of [`try_parse_cell_type_value`]: a value that the shared
/// classification rejects (an invalid or non-finite number, a malformed or
/// out-of-range shared string index, an invalid date) yields
/// [`CellValue::Empty`] instead of an error.
///
/// When `promote_number_to_date` is `true`, numeric cells (and numeric cached
/// formula results) are returned as [`CellValue::Date`] rather than
/// [`CellValue::Number`]. The caller decides whether promotion applies by
/// consulting the cell's style index against its precomputed date-style
/// lookup; this function stays style-agnostic. Date serials are read in the
/// 1900 system.
pub fn parse_cell_type_value(
    cell_type: CellTypeTag,
    value: Option<&str>,
    formula: Option<&sheetkit_xml::worksheet::CellFormula>,
    inline_str: Option<&sheetkit_xml::worksheet::InlineString>,
    sst: &SharedStringTable,
    promote_number_to_date: bool,
) -> CellValue {
    try_parse_cell_type_value(
        cell_type,
        value,
        formula,
        inline_str,
        sst,
        promote_number_to_date,
    )
    .unwrap_or(CellValue::Empty)
}

/// Resolve a cell's typed value from its raw XML components.
///
/// This is the single classification shared by `get_cell_value`, `get_rows`,
/// `get_cols`, the streaming reader, and the raw-transfer encoders, so every
/// read API returns the same value for the same cell:
///
/// - `s`: the shared string at the index; a malformed or out-of-range index
///   is an error.
/// - `n` or no type (unknown types are read as no type): a finite number;
///   anything else, including `NaN` and infinities, is an `invalid number`
///   error. With `promote_number_to_date` the number is a [`CellValue::Date`].
/// - `d`: a numeric serial or an ISO 8601 date or date-time.
/// - `b`: `true` for `1` or `true` (ASCII case-insensitive), else `false`.
/// - `e`: a [`CellValue::Error`] for an Excel error token, otherwise the text
///   as a [`CellValue::String`].
/// - `str`: the text.
/// - `inlineStr`: the direct text followed by every rich-text run (phonetic
///   runs excluded), or the `v` text when there is no inline string.
///
/// Numeric, date, and index values may carry surrounding XML whitespace.
/// An empty numeric, date, or index value reads as [`CellValue::Empty`].
/// A formula cell returns [`CellValue::Formula`]; its cached result follows
/// the same rules, and a cached value they reject is reported as no cached
/// result. Date serials are read in the 1900 system.
pub fn try_parse_cell_type_value(
    cell_type: CellTypeTag,
    value: Option<&str>,
    formula: Option<&sheetkit_xml::worksheet::CellFormula>,
    inline_str: Option<&sheetkit_xml::worksheet::InlineString>,
    sst: &SharedStringTable,
    promote_number_to_date: bool,
) -> Result<CellValue> {
    parse_with_serials(
        cell_type,
        value,
        formula,
        inline_str,
        sst,
        promote_number_to_date,
        DateSerials::Api(DateSystem::V1900),
    )
}

/// [`try_parse_cell_type_value`] with the serials that `serials` selects for
/// date values.
pub(crate) fn parse_with_serials(
    cell_type: CellTypeTag,
    value: Option<&str>,
    formula: Option<&sheetkit_xml::worksheet::CellFormula>,
    inline_str: Option<&sheetkit_xml::worksheet::InlineString>,
    sst: &SharedStringTable,
    promote_number_to_date: bool,
    serials: DateSerials,
) -> Result<CellValue> {
    let inline_text = if cell_type == CellTypeTag::InlineString {
        inline_str.map(inline_string_text)
    } else {
        None
    };
    classify_cell_value(
        cell_type,
        value,
        formula.map(|f| f.value.clone().unwrap_or_default()),
        inline_text,
        sst,
        promote_number_to_date,
        serials,
    )
}

/// Build a [`CellValue`] from classified cell parts. `formula` is the
/// formula expression when the cell has one; `inline_text` is the visible
/// inline-string text when the cell has an inline string.
pub(crate) fn classify_cell_value(
    cell_type: CellTypeTag,
    value: Option<&str>,
    formula: Option<String>,
    inline_text: Option<Cow<'_, str>>,
    sst: &SharedStringTable,
    promote_number_to_date: bool,
    serials: DateSerials,
) -> Result<CellValue> {
    let scalar = classify_cell_scalar(
        cell_type,
        value,
        inline_text,
        sst,
        promote_number_to_date,
        serials,
    );
    if let Some(expr) = formula {
        let result = match scalar {
            Ok(CellScalar::Empty) | Err(_) => None,
            Ok(scalar) => Some(Box::new(scalar.into_cell_value())),
        };
        return Ok(CellValue::Formula { expr, result });
    }
    scalar.map(CellScalar::into_cell_value)
}

/// A cell's scalar value, borrowing its text from the worksheet or the
/// shared string table.
#[derive(Debug, PartialEq)]
pub(crate) enum CellScalar<'a> {
    Empty,
    Number(f64),
    Date(f64),
    Bool(bool),
    Text(Cow<'a, str>),
    SharedString { index: usize, text: &'a str },
    Error(&'a str),
}

impl CellScalar<'_> {
    fn into_cell_value(self) -> CellValue {
        match self {
            CellScalar::Empty => CellValue::Empty,
            CellScalar::Number(n) => CellValue::Number(n),
            CellScalar::Date(n) => CellValue::Date(n),
            CellScalar::Bool(b) => CellValue::Bool(b),
            CellScalar::Text(text) => CellValue::String(text.into_owned()),
            CellScalar::SharedString { text, .. } => CellValue::String(text.to_string()),
            CellScalar::Error(text) => CellValue::Error(text.to_string()),
        }
    }
}

/// Classify a cell's non-formula value. See [`try_parse_cell_type_value`]
/// for the rules; dates get the serials that `serials` selects.
///
/// Inlined so the per-cell encoders match the returned variant without a
/// call and an intermediate value; the cold paths stay out of line.
#[inline(always)]
pub(crate) fn classify_cell_scalar<'a>(
    cell_type: CellTypeTag,
    value: Option<&'a str>,
    inline_text: Option<Cow<'a, str>>,
    sst: &'a SharedStringTable,
    promote_number_to_date: bool,
    serials: DateSerials,
) -> Result<CellScalar<'a>> {
    if cell_type == CellTypeTag::InlineString {
        return Ok(CellScalar::Text(
            inline_text.unwrap_or(Cow::Borrowed(value.unwrap_or(""))),
        ));
    }
    let Some(value) = value else {
        return Ok(CellScalar::Empty);
    };
    let trimmed = match cell_type {
        CellTypeTag::Boolean => return Ok(CellScalar::Bool(parse_cell_bool(value))),
        CellTypeTag::Error => {
            return Ok(if crate::output::is_excel_error_token(value) {
                CellScalar::Error(value)
            } else {
                CellScalar::Text(Cow::Borrowed(value))
            });
        }
        CellTypeTag::FormulaString | CellTypeTag::InlineString => {
            return Ok(CellScalar::Text(Cow::Borrowed(value)));
        }
        CellTypeTag::SharedString | CellTypeTag::Date | CellTypeTag::None | CellTypeTag::Number => {
            trim_xml_whitespace(value)
        }
    };
    if trimmed.is_empty() {
        return Ok(CellScalar::Empty);
    }
    // The other types returned above, so `_` is `None` or `Number`.
    match cell_type {
        CellTypeTag::SharedString => {
            let (index, text) = shared_string_trimmed(sst, trimmed, value)?;
            Ok(CellScalar::SharedString { index, text })
        }
        CellTypeTag::Date => Ok(CellScalar::Date(parse_date_trimmed(
            trimmed, value, serials,
        )?)),
        _ => {
            let number = parse_number_trimmed(trimmed, value)?;
            Ok(if promote_number_to_date {
                CellScalar::Date(serials.of_number(number))
            } else {
                CellScalar::Number(number)
            })
        }
    }
}

/// Map a `t` attribute value to its [`CellTypeTag`], exactly as the worksheet
/// deserializer does: unknown values read as no type.
pub(crate) fn cell_type_tag_from_attr(value: &str) -> CellTypeTag {
    match value {
        "s" => CellTypeTag::SharedString,
        "n" => CellTypeTag::Number,
        "b" => CellTypeTag::Boolean,
        "e" => CellTypeTag::Error,
        "inlineStr" => CellTypeTag::InlineString,
        "str" => CellTypeTag::FormulaString,
        "d" => CellTypeTag::Date,
        _ => CellTypeTag::None,
    }
}

/// Whether `byte` is XML whitespace (space, tab, CR, LF).
#[inline]
fn is_xml_space(byte: u8) -> bool {
    matches!(byte, b' ' | b'\t' | b'\r' | b'\n')
}

/// Strip leading and trailing XML whitespace (space, tab, CR, LF). Returns
/// `value` unchanged without scanning when neither end is whitespace.
#[inline(always)]
fn trim_xml_whitespace(value: &str) -> &str {
    match (value.as_bytes().first(), value.as_bytes().last()) {
        (Some(&first), Some(&last)) if !is_xml_space(first) && !is_xml_space(last) => value,
        _ => trim_padded_xml_whitespace(value),
    }
}

/// Slow path of [`trim_xml_whitespace`] for empty or padded values, kept out
/// of line so the common unpadded case stays small at every call site.
#[inline(never)]
fn trim_padded_xml_whitespace(value: &str) -> &str {
    value.trim_matches(|c| matches!(c, ' ' | '\t' | '\r' | '\n'))
}

/// Parse an already trimmed numeric cell value. Non-finite results (`NaN`,
/// `inf`, or an overflowing literal such as `1e999`) are rejected like any
/// other invalid number; the error quotes `original`, the untrimmed value.
#[inline(always)]
fn parse_number_trimmed(trimmed: &str, original: &str) -> Result<f64> {
    match trimmed.parse::<f64>() {
        Ok(number) if number.is_finite() => Ok(number),
        _ => Err(invalid_number(original)),
    }
}

/// Error for a rejected numeric cell value, kept out of line.
#[cold]
#[inline(never)]
fn invalid_number(original: &str) -> Error {
    Error::Internal(format!("invalid number: {original}"))
}

/// Parse a boolean cell value: `1` or `true` (ASCII case-insensitive) is
/// `true`, anything else is `false`.
#[inline]
fn parse_cell_bool(value: &str) -> bool {
    let value = trim_xml_whitespace(value);
    value == "1" || value.eq_ignore_ascii_case("true")
}

/// Parse an already trimmed shared string index with one table lookup.
/// Returns the index and its text; a malformed index (quoting `original`,
/// the untrimmed value) or a missing entry is an error.
#[inline(always)]
fn shared_string_trimmed<'a>(
    sst: &'a SharedStringTable,
    trimmed: &str,
    original: &str,
) -> Result<(usize, &'a str)> {
    let Ok(index) = trimmed.parse::<usize>() else {
        return Err(invalid_sst_index(original));
    };
    match sst.get(index) {
        Some(text) => Ok((index, text)),
        None => Err(sst_index_out_of_bounds(index)),
    }
}

/// Error for a malformed shared string index, kept out of line.
#[cold]
#[inline(never)]
fn invalid_sst_index(original: &str) -> Error {
    Error::Internal(format!("invalid SST index: {original}"))
}

/// Error for a shared string index past the table, kept out of line.
#[cold]
#[inline(never)]
fn sst_index_out_of_bounds(index: usize) -> Error {
    Error::Internal(format!("SST index {index} out of bounds"))
}

/// Parse an already trimmed `t="d"` cell value: a numeric serial, an ISO 8601
/// date-time, or an ISO 8601 date. The error quotes `original`, the untrimmed
/// value. Only the numeric serial depends on the date system of the workbook.
#[inline(never)]
fn parse_date_trimmed(trimmed: &str, original: &str, serials: DateSerials) -> Result<f64> {
    trimmed
        .parse::<f64>()
        .ok()
        .filter(|serial| serial.is_finite())
        .map(|serial| serials.of_number(serial))
        .or_else(|| {
            crate::date_serial::CivilDateTime::parse_iso(trimmed)
                .map(crate::date_serial::datetime_to_serial)
                .or_else(|| {
                    crate::date_serial::CivilDate::parse_ymd(trimmed)
                        .map(crate::date_serial::date_to_serial)
                })
                .map(|serial| serials.of_text(serial))
        })
        .ok_or_else(|| Error::Internal(format!("invalid ISO date cell value: {original}")))
}

/// Visible text of an inline string: the direct text followed by every
/// rich-text run, the same rule the shared string table uses. Phonetic runs
/// are not visible text. Borrows when there is at most one text part.
pub(crate) fn inline_string_text(inline: &sheetkit_xml::worksheet::InlineString) -> Cow<'_, str> {
    match (inline.t.as_deref(), inline.r.as_slice()) {
        (text, []) => Cow::Borrowed(text.unwrap_or("")),
        (None, [run]) => Cow::Borrowed(run.t.value.as_str()),
        (text, runs) => {
            let mut visible = String::with_capacity(inline_string_text_len(inline));
            visible.push_str(text.unwrap_or(""));
            for run in runs {
                visible.push_str(&run.t.value);
            }
            Cow::Owned(visible)
        }
    }
}

/// Byte length of [`inline_string_text`] without building it.
pub(crate) fn inline_string_text_len(inline: &sheetkit_xml::worksheet::InlineString) -> usize {
    inline
        .r
        .iter()
        .fold(inline.t.as_ref().map_or(0, String::len), |total, run| {
            total.saturating_add(run.t.value.len())
        })
}

/// Resolve the value of an XML cell to a [`CellValue`], using the SST for
/// shared string lookups. Thin wrapper over [`parse_cell_type_value`] that
/// also consults `style_is_date` (indexed by `cell.s`) to decide whether a
/// numeric cell should be surfaced as a date.
///
/// Lenient form of [`try_resolve_cell_value`]: a malformed value yields
/// [`CellValue::Empty`].
///
/// Pass an empty slice to disable date promotion; the returned values will
/// then be spec-literal (`CellValue::Number` for `t="n"` cells regardless
/// of number format). Date serials are read in the 1900 system.
pub fn resolve_cell_value(
    cell: &sheetkit_xml::worksheet::Cell,
    sst: &SharedStringTable,
    style_is_date: &[bool],
) -> CellValue {
    try_resolve_cell_value(cell, sst, style_is_date).unwrap_or(CellValue::Empty)
}

/// Resolve the value of an XML cell like [`resolve_cell_value`], reporting a
/// value that [`try_parse_cell_type_value`] rejects as an error.
pub fn try_resolve_cell_value(
    cell: &sheetkit_xml::worksheet::Cell,
    sst: &SharedStringTable,
    style_is_date: &[bool],
) -> Result<CellValue> {
    resolve_with_dates(cell, sst, DateCells::in_1900(style_is_date))
}

/// [`try_resolve_cell_value`] with the date cells of a workbook.
pub(crate) fn resolve_with_dates(
    cell: &sheetkit_xml::worksheet::Cell,
    sst: &SharedStringTable,
    dates: DateCells<'_>,
) -> Result<CellValue> {
    let promote_number_to_date = dates.is_date_style(cell.s);
    // Plain shared-string, numeric, and boolean cells make up most sheets.
    // They take the rules of `classify_cell_scalar` here, through the same
    // helpers, so the hot read loops skip the general dispatch.
    if cell.f.is_none() {
        match cell.t {
            CellTypeTag::Boolean => {
                return Ok(match cell.v.as_deref() {
                    Some(value) => CellValue::Bool(parse_cell_bool(value)),
                    None => CellValue::Empty,
                });
            }
            CellTypeTag::SharedString | CellTypeTag::None | CellTypeTag::Number => {
                let Some(value) = cell.v.as_deref() else {
                    return Ok(CellValue::Empty);
                };
                let trimmed = trim_xml_whitespace(value);
                if trimmed.is_empty() {
                    return Ok(CellValue::Empty);
                }
                if cell.t == CellTypeTag::SharedString {
                    return shared_string_trimmed(sst, trimmed, value)
                        .map(|(_, text)| CellValue::String(text.to_string()));
                }
                return parse_number_trimmed(trimmed, value).map(|number| {
                    if promote_number_to_date {
                        CellValue::Date(dates.serials().of_number(number))
                    } else {
                        CellValue::Number(number)
                    }
                });
            }
            _ => {}
        }
    }
    try_resolve_cell_value_slow(cell, sst, promote_number_to_date, dates.serials())
}

/// Resolve any cell [`resolve_with_dates`] does not handle inline, through
/// [`parse_with_serials`]. Kept out of line so the plain-cell path
/// stays small.
#[inline(never)]
fn try_resolve_cell_value_slow(
    cell: &sheetkit_xml::worksheet::Cell,
    sst: &SharedStringTable,
    promote_number_to_date: bool,
    serials: DateSerials,
) -> Result<CellValue> {
    parse_with_serials(
        cell.t,
        cell.v.as_deref(),
        cell.f.as_deref(),
        cell.is.as_deref(),
        sst,
        promote_number_to_date,
        serials,
    )
}

/// Insert `count` empty rows starting at `start_row`, shifting existing rows
/// at and below `start_row` downward.
///
/// Cell references inside shifted rows are updated so that e.g. "B5" becomes
/// "B8" when 3 rows are inserted at row 5.
pub fn insert_rows(ws: &mut WorksheetXml, start_row: u32, count: u32) -> Result<()> {
    check_insert_rows(ws, start_row, count)?;

    // Shift rows that are >= start_row downward by `count`.
    // Iterate in reverse to avoid overwriting.
    for row in ws.sheet_data.rows.iter_mut().rev() {
        if row.r >= start_row {
            let new_row_num = row.r + count;
            shift_row_cells(row, new_row_num)?;
            row.r = new_row_num;
        }
    }

    Ok(())
}

/// Check that [`insert_rows`] with the same arguments would succeed.
pub(crate) fn check_insert_rows(ws: &WorksheetXml, start_row: u32, count: u32) -> Result<()> {
    if start_row == 0 {
        return Err(Error::InvalidRowNumber(0));
    }
    if count == 0 {
        return Ok(());
    }
    let max_existing = ws.sheet_data.rows.iter().map(|r| r.r).max().unwrap_or(0);
    let furthest = max_existing.max(start_row);
    if furthest.checked_add(count).is_none_or(|v| v > MAX_ROWS) {
        return Err(Error::InvalidRowNumber(furthest.saturating_add(count)));
    }
    check_cell_references(ws, start_row)
}

/// Check that every cell of the rows from `first_row` on has a valid
/// reference, so that shifting them cannot stop halfway.
fn check_cell_references(ws: &WorksheetXml, first_row: u32) -> Result<()> {
    let moved = ws.sheet_data.rows.iter().filter(|row| row.r >= first_row);
    for cell in moved.flat_map(|row| &row.cells) {
        cell_name_to_coordinates(cell.r.as_str())?;
    }
    Ok(())
}

/// Remove a single row, shifting rows below it upward by one.
pub fn remove_row(ws: &mut WorksheetXml, row: u32) -> Result<()> {
    remove_rows(ws, row, 1)
}

/// Remove `count` rows starting at `start_row`, shifting the rows below them
/// upward by `count`. The part of the band past the last row is ignored.
pub fn remove_rows(ws: &mut WorksheetXml, start_row: u32, count: u32) -> Result<()> {
    check_remove_rows(ws, start_row, count)?;
    if count == 0 {
        return Ok(());
    }
    let last_removed = start_row.saturating_add(count - 1);
    ws.sheet_data
        .rows
        .retain(|row| !(start_row..=last_removed).contains(&row.r));
    for row in ws.sheet_data.rows.iter_mut() {
        if row.r > last_removed {
            let new_row_num = row.r - count;
            shift_row_cells(row, new_row_num)?;
            row.r = new_row_num;
        }
    }

    Ok(())
}

/// Check that [`remove_rows`] with the same arguments would succeed.
pub(crate) fn check_remove_rows(ws: &WorksheetXml, start_row: u32, count: u32) -> Result<()> {
    if start_row == 0 {
        return Err(Error::InvalidRowNumber(0));
    }
    check_cell_references(ws, start_row.saturating_add(count))
}

/// Duplicate a row, inserting the copy directly below the source row.
pub fn duplicate_row(ws: &mut WorksheetXml, row: u32) -> Result<()> {
    duplicate_row_to(ws, row, row + 1)
}

/// Duplicate a row to a specific target row number. Existing rows at and
/// below `target` are shifted down to make room.
pub fn duplicate_row_to(ws: &mut WorksheetXml, row: u32, target: u32) -> Result<()> {
    if row == 0 {
        return Err(Error::InvalidRowNumber(0));
    }
    if target == 0 {
        return Err(Error::InvalidRowNumber(0));
    }
    if target > MAX_ROWS {
        return Err(Error::InvalidRowNumber(target));
    }

    // Find and clone the source row via binary search.
    let source = ws
        .sheet_data
        .rows
        .binary_search_by_key(&row, |r| r.r)
        .ok()
        .map(|idx| ws.sheet_data.rows[idx].clone())
        .ok_or(Error::InvalidRowNumber(row))?;

    // Shift existing rows at target downward.
    insert_rows(ws, target, 1)?;

    // Build the duplicated row with updated cell references.
    let mut new_row = source;
    shift_row_cells(&mut new_row, target)?;
    new_row.r = target;

    // Insert the new row in sorted position via binary search.
    match ws.sheet_data.rows.binary_search_by_key(&target, |r| r.r) {
        Ok(idx) => ws.sheet_data.rows[idx] = new_row,
        Err(pos) => ws.sheet_data.rows.insert(pos, new_row),
    }

    Ok(())
}

/// Set the height of a row in points. Creates the row if it does not exist.
///
/// Valid range: `0.0 ..= 409.0`.
pub fn set_row_height(ws: &mut WorksheetXml, row: u32, height: f64) -> Result<()> {
    if row == 0 || row > MAX_ROWS {
        return Err(Error::InvalidRowNumber(row));
    }
    if !(0.0..=MAX_ROW_HEIGHT).contains(&height) {
        return Err(Error::RowHeightExceeded {
            height,
            max: MAX_ROW_HEIGHT,
        });
    }

    let r = find_or_create_row(ws, row);
    r.ht = Some(height);
    r.custom_height = Some(true);
    Ok(())
}

/// Get the height of a row. Returns `None` if the row does not exist or has
/// no explicit height set.
pub fn get_row_height(ws: &WorksheetXml, row: u32) -> Option<f64> {
    ws.sheet_data
        .rows
        .binary_search_by_key(&row, |r| r.r)
        .ok()
        .and_then(|idx| ws.sheet_data.rows[idx].ht)
}

/// Set the visibility of a row. Creates the row if it does not exist.
pub fn set_row_visible(ws: &mut WorksheetXml, row: u32, visible: bool) -> Result<()> {
    if row == 0 || row > MAX_ROWS {
        return Err(Error::InvalidRowNumber(row));
    }

    let r = find_or_create_row(ws, row);
    r.hidden = if visible { None } else { Some(true) };
    Ok(())
}

/// Get the visibility of a row. Returns true if visible (not hidden).
///
/// Rows are visible by default, so this returns true if the row does not
/// exist or has no explicit `hidden` attribute.
pub fn get_row_visible(ws: &WorksheetXml, row: u32) -> bool {
    ws.sheet_data
        .rows
        .binary_search_by_key(&row, |r| r.r)
        .ok()
        .and_then(|idx| ws.sheet_data.rows[idx].hidden)
        .map(|h| !h)
        .unwrap_or(true)
}

/// Get the outline (grouping) level of a row. Returns 0 if not set.
pub fn get_row_outline_level(ws: &WorksheetXml, row: u32) -> u8 {
    ws.sheet_data
        .rows
        .binary_search_by_key(&row, |r| r.r)
        .ok()
        .and_then(|idx| ws.sheet_data.rows[idx].outline_level)
        .unwrap_or(0)
}

/// Set the outline (grouping) level of a row.
///
/// Valid range: `0..=7` (Excel supports up to 7 outline levels).
pub fn set_row_outline_level(ws: &mut WorksheetXml, row: u32, level: u8) -> Result<()> {
    if row == 0 || row > MAX_ROWS {
        return Err(Error::InvalidRowNumber(row));
    }
    if level > 7 {
        return Err(Error::OutlineLevelExceeded { level, max: 7 });
    }

    let r = find_or_create_row(ws, row);
    r.outline_level = if level == 0 { None } else { Some(level) };
    Ok(())
}

/// Set the style for an entire row. The `style_id` is the ID returned by
/// `add_style()`. Setting a row style applies the `s` attribute on the row
/// element and marks `customFormat` so Excel honours it.  Existing cells in
/// the row also have their individual style updated.
pub fn set_row_style(ws: &mut WorksheetXml, row: u32, style_id: u32) -> Result<()> {
    if row == 0 || row > MAX_ROWS {
        return Err(Error::InvalidRowNumber(row));
    }

    let r = find_or_create_row(ws, row);
    r.s = Some(style_id);
    r.custom_format = if style_id == 0 { None } else { Some(true) };

    // Apply to all existing cells in the row.
    for cell in r.cells.iter_mut() {
        cell.s = Some(style_id);
    }
    Ok(())
}

/// Get the style ID for a row. Returns 0 (default) if the row does not
/// exist or has no explicit style.
pub fn get_row_style(ws: &WorksheetXml, row: u32) -> u32 {
    ws.sheet_data
        .rows
        .binary_search_by_key(&row, |r| r.r)
        .ok()
        .and_then(|idx| ws.sheet_data.rows[idx].s)
        .unwrap_or(0)
}

/// Update all cell references in a row to point to `new_row_num`.
fn shift_row_cells(row: &mut Row, new_row_num: u32) -> Result<()> {
    for cell in row.cells.iter_mut() {
        let (col, _) = cell_name_to_coordinates(cell.r.as_str())?;
        cell.r = compact_cell_ref(col, new_row_num)?;
        cell.col = col;
    }
    Ok(())
}

/// Find an existing row or create a new empty one, keeping rows sorted.
/// Uses binary search for O(log n) lookup instead of linear scan.
fn find_or_create_row(ws: &mut WorksheetXml, row: u32) -> &mut Row {
    match ws.sheet_data.rows.binary_search_by_key(&row, |r| r.r) {
        Ok(idx) => &mut ws.sheet_data.rows[idx],
        Err(pos) => {
            ws.sheet_data.rows.insert(
                pos,
                Row {
                    r: row,
                    ..Default::default()
                },
            );
            &mut ws.sheet_data.rows[pos]
        }
    }
}

#[cfg(test)]
#[allow(clippy::field_reassign_with_default)]
mod tests {
    use super::*;
    use sheetkit_xml::worksheet::{Cell, CellTypeTag, SheetData};

    /// Helper: build a minimal worksheet with some pre-populated rows.
    fn sample_ws() -> WorksheetXml {
        let mut ws = WorksheetXml::default();
        ws.sheet_data = SheetData {
            rows: vec![
                Row {
                    r: 1,
                    cells: vec![
                        Cell {
                            r: "A1".try_into().unwrap(),
                            col: 1,
                            v: Some("10".to_string()),
                            ..Default::default()
                        },
                        Cell {
                            r: "B1".try_into().unwrap(),
                            col: 2,
                            v: Some("20".to_string()),
                            ..Default::default()
                        },
                    ],
                    ..Default::default()
                },
                Row {
                    r: 2,
                    cells: vec![Cell {
                        r: "A2".try_into().unwrap(),
                        col: 1,
                        v: Some("30".to_string()),
                        ..Default::default()
                    }],
                    ..Default::default()
                },
                Row {
                    r: 5,
                    cells: vec![Cell {
                        r: "C5".try_into().unwrap(),
                        col: 3,
                        v: Some("50".to_string()),
                        ..Default::default()
                    }],
                    ..Default::default()
                },
            ],
        };
        ws
    }

    #[test]
    fn bounded_rows_charge_repeated_shared_strings_before_cloning() {
        let mut sst = SharedStringTable::new();
        sst.add(&"x".repeat(1_024));
        let mut ws = WorksheetXml::default();
        ws.sheet_data.rows.push(Row {
            r: 1,
            cells: vec![
                Cell {
                    r: "A1".try_into().unwrap(),
                    col: 1,
                    t: CellTypeTag::SharedString,
                    v: Some("0".to_string()),
                    ..Default::default()
                },
                Cell {
                    r: "B1".try_into().unwrap(),
                    col: 2,
                    t: CellTypeTag::SharedString,
                    v: Some("0".to_string()),
                    ..Default::default()
                },
            ],
            ..Default::default()
        });
        let exact = u64::try_from(std::mem::size_of::<(u32, Vec<(u32, CellValue)>)>()).unwrap()
            + 2 * (u64::try_from(std::mem::size_of::<(u32, CellValue)>()).unwrap() + 1_024);
        let exact_limits = TraversalLimits::new(1, 2, 2, exact).unwrap();

        let bounded = get_rows_with_limits(&ws, &sst, &[], exact_limits).unwrap();
        assert_eq!(bounded, get_rows(&ws, &sst, &[]).unwrap());

        let error = get_rows_with_limits(
            &ws,
            &sst,
            &[],
            TraversalLimits::new(1, 2, 2, exact - 1).unwrap(),
        )
        .unwrap_err();
        let Error::ResourceLimitExceeded(metadata) = error else {
            panic!("expected resource limit error");
        };
        assert_eq!(
            metadata.dimension(),
            crate::ResourceDimension::RetainedBytes
        );
        assert_eq!(metadata.limit(), exact - 1);
        assert_eq!(metadata.observed(), exact);

        let error = get_rows_with_limits(
            &ws,
            &sst,
            &[],
            TraversalLimits::new(1, 1, 2, exact).unwrap(),
        )
        .unwrap_err();
        let Error::ResourceLimitExceeded(metadata) = error else {
            panic!("expected resource limit error");
        };
        assert_eq!(metadata.dimension(), crate::ResourceDimension::ColumnCount);
        assert_eq!(metadata.limit(), 1);
        assert_eq!(metadata.observed(), 2);
    }

    #[test]
    fn test_insert_rows_shifts_cells_down() {
        let mut ws = sample_ws();
        insert_rows(&mut ws, 2, 3).unwrap();

        // Row 1 should be untouched.
        assert_eq!(ws.sheet_data.rows[0].r, 1);
        assert_eq!(ws.sheet_data.rows[0].cells[0].r, "A1");

        // Row 2 -> 5 (shifted by 3).
        assert_eq!(ws.sheet_data.rows[1].r, 5);
        assert_eq!(ws.sheet_data.rows[1].cells[0].r, "A5");

        // Row 5 -> 8 (shifted by 3).
        assert_eq!(ws.sheet_data.rows[2].r, 8);
        assert_eq!(ws.sheet_data.rows[2].cells[0].r, "C8");
    }

    #[test]
    fn test_insert_rows_at_row_1() {
        let mut ws = sample_ws();
        insert_rows(&mut ws, 1, 2).unwrap();

        // All rows shift by 2.
        assert_eq!(ws.sheet_data.rows[0].r, 3);
        assert_eq!(ws.sheet_data.rows[0].cells[0].r, "A3");
        assert_eq!(ws.sheet_data.rows[1].r, 4);
        assert_eq!(ws.sheet_data.rows[2].r, 7);
    }

    #[test]
    fn test_insert_rows_count_zero_is_noop() {
        let mut ws = sample_ws();
        insert_rows(&mut ws, 1, 0).unwrap();
        assert_eq!(ws.sheet_data.rows[0].r, 1);
        assert_eq!(ws.sheet_data.rows[1].r, 2);
        assert_eq!(ws.sheet_data.rows[2].r, 5);
    }

    #[test]
    fn test_insert_rows_row_zero_returns_error() {
        let mut ws = sample_ws();
        let result = insert_rows(&mut ws, 0, 1);
        assert!(result.is_err());
    }

    #[test]
    fn test_insert_rows_beyond_max_returns_error() {
        let mut ws = WorksheetXml::default();
        ws.sheet_data.rows.push(Row {
            r: MAX_ROWS,
            ..Default::default()
        });
        let result = insert_rows(&mut ws, 1, 1);
        assert!(result.is_err());
    }

    #[test]
    fn test_insert_rows_u32_overflow_returns_error_without_mutation() {
        let mut ws = sample_ws();
        let before = ws.clone();

        let result = insert_rows(&mut ws, 1, u32::MAX);

        assert!(matches!(result, Err(Error::InvalidRowNumber(u32::MAX))));
        assert_eq!(ws, before);
    }

    #[test]
    fn test_insert_rows_on_empty_sheet() {
        let mut ws = WorksheetXml::default();
        insert_rows(&mut ws, 1, 5).unwrap();
        assert!(ws.sheet_data.rows.is_empty());
    }

    #[test]
    fn test_remove_row_shifts_up() {
        let mut ws = sample_ws();
        remove_row(&mut ws, 2).unwrap();

        // Row 1 untouched.
        assert_eq!(ws.sheet_data.rows[0].r, 1);
        assert_eq!(ws.sheet_data.rows[0].cells[0].r, "A1");

        // Original row 2 is gone; row 5 shifted to 4.
        assert_eq!(ws.sheet_data.rows.len(), 2);
        assert_eq!(ws.sheet_data.rows[1].r, 4);
        assert_eq!(ws.sheet_data.rows[1].cells[0].r, "C4");
    }

    #[test]
    fn test_remove_first_row() {
        let mut ws = sample_ws();
        remove_row(&mut ws, 1).unwrap();

        // Remaining rows shift up.
        assert_eq!(ws.sheet_data.rows[0].r, 1);
        assert_eq!(ws.sheet_data.rows[0].cells[0].r, "A1");
        assert_eq!(ws.sheet_data.rows[1].r, 4);
    }

    #[test]
    fn test_remove_nonexistent_row_still_shifts() {
        let mut ws = sample_ws();
        // Row 3 doesn't exist, but rows below should shift.
        remove_row(&mut ws, 3).unwrap();
        assert_eq!(ws.sheet_data.rows.len(), 3); // no row removed
        assert_eq!(ws.sheet_data.rows[2].r, 4); // row 5 -> 4
    }

    #[test]
    fn test_remove_row_zero_returns_error() {
        let mut ws = sample_ws();
        let result = remove_row(&mut ws, 0);
        assert!(result.is_err());
    }

    #[test]
    fn test_duplicate_row_inserts_copy_below() {
        let mut ws = sample_ws();
        duplicate_row(&mut ws, 1).unwrap();

        // Row 1 stays.
        assert_eq!(ws.sheet_data.rows[0].r, 1);
        assert_eq!(ws.sheet_data.rows[0].cells[0].r, "A1");
        assert_eq!(ws.sheet_data.rows[0].cells[0].v, Some("10".to_string()));

        // Row 2 is the duplicate with updated refs.
        assert_eq!(ws.sheet_data.rows[1].r, 2);
        assert_eq!(ws.sheet_data.rows[1].cells[0].r, "A2");
        assert_eq!(ws.sheet_data.rows[1].cells[0].v, Some("10".to_string()));
        assert_eq!(ws.sheet_data.rows[1].cells.len(), 2);

        // Original row 2 shifted to 3.
        assert_eq!(ws.sheet_data.rows[2].r, 3);
        assert_eq!(ws.sheet_data.rows[2].cells[0].r, "A3");
    }

    #[test]
    fn test_duplicate_row_to_specific_target() {
        let mut ws = sample_ws();
        duplicate_row_to(&mut ws, 1, 5).unwrap();

        // Row 1 unchanged.
        assert_eq!(ws.sheet_data.rows[0].r, 1);

        // Target row 5 is the copy.
        let row5 = ws.sheet_data.rows.iter().find(|r| r.r == 5).unwrap();
        assert_eq!(row5.cells[0].r, "A5");
        assert_eq!(row5.cells[0].v, Some("10".to_string()));

        // Original row 5 shifted to 6.
        let row6 = ws.sheet_data.rows.iter().find(|r| r.r == 6).unwrap();
        assert_eq!(row6.cells[0].r, "C6");
    }

    #[test]
    fn test_duplicate_nonexistent_row_returns_error() {
        let mut ws = sample_ws();
        let result = duplicate_row(&mut ws, 99);
        assert!(result.is_err());
    }

    #[test]
    fn test_set_and_get_row_height() {
        let mut ws = sample_ws();
        set_row_height(&mut ws, 1, 25.5).unwrap();

        assert_eq!(get_row_height(&ws, 1), Some(25.5));
        let row = ws.sheet_data.rows.iter().find(|r| r.r == 1).unwrap();
        assert_eq!(row.custom_height, Some(true));
    }

    #[test]
    fn test_set_row_height_creates_row_if_missing() {
        let mut ws = WorksheetXml::default();
        set_row_height(&mut ws, 10, 30.0).unwrap();

        assert_eq!(get_row_height(&ws, 10), Some(30.0));
        assert_eq!(ws.sheet_data.rows.len(), 1);
        assert_eq!(ws.sheet_data.rows[0].r, 10);
    }

    #[test]
    fn test_set_row_height_zero_is_valid() {
        let mut ws = WorksheetXml::default();
        set_row_height(&mut ws, 1, 0.0).unwrap();
        assert_eq!(get_row_height(&ws, 1), Some(0.0));
    }

    #[test]
    fn test_set_row_height_max_is_valid() {
        let mut ws = WorksheetXml::default();
        set_row_height(&mut ws, 1, 409.0).unwrap();
        assert_eq!(get_row_height(&ws, 1), Some(409.0));
    }

    #[test]
    fn test_set_row_height_exceeds_max_returns_error() {
        let mut ws = WorksheetXml::default();
        let result = set_row_height(&mut ws, 1, 410.0);
        assert!(result.is_err());
        assert!(matches!(
            result.unwrap_err(),
            Error::RowHeightExceeded { .. }
        ));
    }

    #[test]
    fn test_set_row_height_negative_returns_error() {
        let mut ws = WorksheetXml::default();
        let result = set_row_height(&mut ws, 1, -1.0);
        assert!(result.is_err());
    }

    #[test]
    fn test_set_row_height_row_zero_returns_error() {
        let mut ws = WorksheetXml::default();
        let result = set_row_height(&mut ws, 0, 15.0);
        assert!(result.is_err());
    }

    #[test]
    fn test_get_row_height_nonexistent_returns_none() {
        let ws = WorksheetXml::default();
        assert_eq!(get_row_height(&ws, 99), None);
    }

    #[test]
    fn test_set_row_hidden() {
        let mut ws = sample_ws();
        set_row_visible(&mut ws, 1, false).unwrap();

        let row = ws.sheet_data.rows.iter().find(|r| r.r == 1).unwrap();
        assert_eq!(row.hidden, Some(true));
    }

    #[test]
    fn test_set_row_visible_clears_hidden() {
        let mut ws = sample_ws();
        set_row_visible(&mut ws, 1, false).unwrap();
        set_row_visible(&mut ws, 1, true).unwrap();

        let row = ws.sheet_data.rows.iter().find(|r| r.r == 1).unwrap();
        assert_eq!(row.hidden, None);
    }

    #[test]
    fn test_set_row_visible_creates_row_if_missing() {
        let mut ws = WorksheetXml::default();
        set_row_visible(&mut ws, 3, false).unwrap();
        assert_eq!(ws.sheet_data.rows.len(), 1);
        assert_eq!(ws.sheet_data.rows[0].r, 3);
        assert_eq!(ws.sheet_data.rows[0].hidden, Some(true));
    }

    #[test]
    fn test_set_row_visible_row_zero_returns_error() {
        let mut ws = WorksheetXml::default();
        let result = set_row_visible(&mut ws, 0, true);
        assert!(result.is_err());
    }

    #[test]
    fn test_set_row_outline_level() {
        let mut ws = sample_ws();
        set_row_outline_level(&mut ws, 1, 3).unwrap();

        let row = ws.sheet_data.rows.iter().find(|r| r.r == 1).unwrap();
        assert_eq!(row.outline_level, Some(3));
    }

    #[test]
    fn test_set_row_outline_level_zero_clears() {
        let mut ws = sample_ws();
        set_row_outline_level(&mut ws, 1, 3).unwrap();
        set_row_outline_level(&mut ws, 1, 0).unwrap();

        let row = ws.sheet_data.rows.iter().find(|r| r.r == 1).unwrap();
        assert_eq!(row.outline_level, None);
    }

    #[test]
    fn test_set_row_outline_level_exceeds_max_returns_error() {
        let mut ws = sample_ws();
        let result = set_row_outline_level(&mut ws, 1, 8);
        assert!(result.is_err());
    }

    #[test]
    fn test_set_row_outline_level_row_zero_returns_error() {
        let mut ws = WorksheetXml::default();
        let result = set_row_outline_level(&mut ws, 0, 1);
        assert!(result.is_err());
    }

    #[test]
    fn test_get_row_visible_default_is_true() {
        let ws = sample_ws();
        assert!(get_row_visible(&ws, 1));
    }

    #[test]
    fn test_get_row_visible_nonexistent_row_is_true() {
        let ws = WorksheetXml::default();
        assert!(get_row_visible(&ws, 99));
    }

    #[test]
    fn test_get_row_visible_after_hide() {
        let mut ws = sample_ws();
        set_row_visible(&mut ws, 1, false).unwrap();
        assert!(!get_row_visible(&ws, 1));
    }

    #[test]
    fn test_get_row_visible_after_hide_then_show() {
        let mut ws = sample_ws();
        set_row_visible(&mut ws, 1, false).unwrap();
        set_row_visible(&mut ws, 1, true).unwrap();
        assert!(get_row_visible(&ws, 1));
    }

    #[test]
    fn test_get_row_outline_level_default_is_zero() {
        let ws = sample_ws();
        assert_eq!(get_row_outline_level(&ws, 1), 0);
    }

    #[test]
    fn test_get_row_outline_level_nonexistent_row() {
        let ws = WorksheetXml::default();
        assert_eq!(get_row_outline_level(&ws, 99), 0);
    }

    #[test]
    fn test_get_row_outline_level_after_set() {
        let mut ws = sample_ws();
        set_row_outline_level(&mut ws, 1, 5).unwrap();
        assert_eq!(get_row_outline_level(&ws, 1), 5);
    }

    #[test]
    fn test_get_row_outline_level_after_clear() {
        let mut ws = sample_ws();
        set_row_outline_level(&mut ws, 1, 3).unwrap();
        set_row_outline_level(&mut ws, 1, 0).unwrap();
        assert_eq!(get_row_outline_level(&ws, 1), 0);
    }

    // -- get_rows tests --

    #[test]
    fn test_get_rows_empty_sheet() {
        let ws = WorksheetXml::default();
        let sst = SharedStringTable::new();
        let rows = get_rows(&ws, &sst, &[]).unwrap();
        assert!(rows.is_empty());
    }

    #[test]
    fn test_get_rows_returns_numeric_values() {
        let ws = sample_ws();
        let sst = SharedStringTable::new();
        let rows = get_rows(&ws, &sst, &[]).unwrap();

        assert_eq!(rows.len(), 3);

        // Row 1: A1=10, B1=20
        assert_eq!(rows[0].0, 1);
        assert_eq!(rows[0].1.len(), 2);
        assert_eq!(rows[0].1[0].0, 1);
        assert_eq!(rows[0].1[0].1, CellValue::Number(10.0));
        assert_eq!(rows[0].1[1].0, 2);
        assert_eq!(rows[0].1[1].1, CellValue::Number(20.0));

        // Row 2: A2=30
        assert_eq!(rows[1].0, 2);
        assert_eq!(rows[1].1.len(), 1);
        assert_eq!(rows[1].1[0].0, 1);
        assert_eq!(rows[1].1[0].1, CellValue::Number(30.0));

        // Row 5: C5=50 (sparse -- rows 3 and 4 skipped)
        assert_eq!(rows[2].0, 5);
        assert_eq!(rows[2].1.len(), 1);
        assert_eq!(rows[2].1[0].0, 3);
        assert_eq!(rows[2].1[0].1, CellValue::Number(50.0));
    }

    #[test]
    fn test_get_rows_shared_strings() {
        let mut sst = SharedStringTable::new();
        sst.add("hello");
        sst.add("world");

        let mut ws = WorksheetXml::default();
        ws.sheet_data = SheetData {
            rows: vec![Row {
                r: 1,
                cells: vec![
                    Cell {
                        r: "A1".try_into().unwrap(),
                        col: 1,
                        t: CellTypeTag::SharedString,
                        v: Some("0".to_string()),
                        ..Default::default()
                    },
                    Cell {
                        r: "B1".try_into().unwrap(),
                        col: 2,
                        t: CellTypeTag::SharedString,
                        v: Some("1".to_string()),
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
        };

        let rows = get_rows(&ws, &sst, &[]).unwrap();
        assert_eq!(rows.len(), 1);
        assert_eq!(rows[0].1[0].1, CellValue::String("hello".to_string()));
        assert_eq!(rows[0].1[1].1, CellValue::String("world".to_string()));
    }

    #[test]
    fn test_get_rows_mixed_types() {
        let mut sst = SharedStringTable::new();
        sst.add("text");

        let mut ws = WorksheetXml::default();
        ws.sheet_data = SheetData {
            rows: vec![Row {
                r: 1,
                cells: vec![
                    Cell {
                        r: "A1".try_into().unwrap(),
                        col: 1,
                        t: CellTypeTag::SharedString,
                        v: Some("0".to_string()),
                        ..Default::default()
                    },
                    Cell {
                        r: "B1".try_into().unwrap(),
                        col: 2,
                        v: Some("42.5".to_string()),
                        ..Default::default()
                    },
                    Cell {
                        r: "C1".try_into().unwrap(),
                        col: 3,
                        t: CellTypeTag::Boolean,
                        v: Some("1".to_string()),
                        ..Default::default()
                    },
                    Cell {
                        r: "D1".try_into().unwrap(),
                        col: 4,
                        t: CellTypeTag::Error,
                        v: Some("#DIV/0!".to_string()),
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
        };

        let rows = get_rows(&ws, &sst, &[]).unwrap();
        assert_eq!(rows.len(), 1);
        assert_eq!(rows[0].1[0].1, CellValue::String("text".to_string()));
        assert_eq!(rows[0].1[1].1, CellValue::Number(42.5));
        assert_eq!(rows[0].1[2].1, CellValue::Bool(true));
        assert_eq!(rows[0].1[3].1, CellValue::Error("#DIV/0!".to_string()));
    }

    #[test]
    fn test_get_rows_skips_rows_with_no_cells() {
        let mut ws = WorksheetXml::default();
        ws.sheet_data = SheetData {
            rows: vec![
                Row {
                    r: 1,
                    cells: vec![Cell {
                        r: "A1".try_into().unwrap(),
                        col: 1,
                        v: Some("1".to_string()),
                        ..Default::default()
                    }],
                    ..Default::default()
                },
                // Row 2 exists but has no cells (e.g., only has row height set).
                Row {
                    r: 2,
                    ht: Some(30.0),
                    custom_height: Some(true),
                    ..Default::default()
                },
                Row {
                    r: 3,
                    cells: vec![Cell {
                        r: "A3".try_into().unwrap(),
                        col: 1,
                        v: Some("3".to_string()),
                        ..Default::default()
                    }],
                    ..Default::default()
                },
            ],
        };

        let sst = SharedStringTable::new();
        let rows = get_rows(&ws, &sst, &[]).unwrap();
        // Only rows 1 and 3 should be returned (row 2 has no cells).
        assert_eq!(rows.len(), 2);
        assert_eq!(rows[0].0, 1);
        assert_eq!(rows[1].0, 3);
    }

    #[test]
    fn test_get_rows_with_formula() {
        let mut ws = WorksheetXml::default();
        ws.sheet_data = SheetData {
            rows: vec![Row {
                r: 1,
                cells: vec![Cell {
                    r: "A1".try_into().unwrap(),
                    col: 1,
                    v: Some("42".to_string()),
                    f: Some(Box::new(sheetkit_xml::worksheet::CellFormula {
                        value: Some("B1+C1".to_string()),
                        ..Default::default()
                    })),
                    ..Default::default()
                }],
                ..Default::default()
            }],
        };

        let sst = SharedStringTable::new();
        let rows = get_rows(&ws, &sst, &[]).unwrap();
        assert_eq!(rows.len(), 1);
        match &rows[0].1[0].1 {
            CellValue::Formula { expr, result } => {
                assert_eq!(expr, "B1+C1");
                assert_eq!(*result, Some(Box::new(CellValue::Number(42.0))));
            }
            _ => panic!("expected Formula"),
        }
    }

    #[test]
    fn test_formula_cached_results_preserve_cell_types() {
        let formula = sheetkit_xml::worksheet::CellFormula {
            value: Some("A1".to_string()),
            ..Default::default()
        };
        let sst = SharedStringTable::new();

        let cases = [
            (CellTypeTag::Boolean, "1", false, CellValue::Bool(true)),
            (
                CellTypeTag::Error,
                "#N/A",
                false,
                CellValue::Error("#N/A".to_string()),
            ),
            (
                CellTypeTag::FormulaString,
                "=dangerous text",
                false,
                CellValue::String("=dangerous text".to_string()),
            ),
            (
                CellTypeTag::Number,
                "45292",
                true,
                CellValue::Date(45_292.0),
            ),
        ];

        for (cell_type, value, promote_number_to_date, expected) in cases {
            let resolved = parse_cell_type_value(
                cell_type,
                Some(value),
                Some(&formula),
                None,
                &sst,
                promote_number_to_date,
            );
            assert_eq!(
                resolved,
                CellValue::Formula {
                    expr: "A1".to_string(),
                    result: Some(Box::new(expected)),
                }
            );
        }
    }

    #[test]
    fn test_invalid_error_payloads_are_classified_as_text() {
        let formula = sheetkit_xml::worksheet::CellFormula {
            value: Some("A1".to_string()),
            ..Default::default()
        };
        let sst = SharedStringTable::new();

        assert_eq!(
            parse_cell_type_value(CellTypeTag::Error, Some("=direct"), None, None, &sst, false,),
            CellValue::String("=direct".to_string())
        );
        assert_eq!(
            parse_cell_type_value(
                CellTypeTag::Error,
                Some("+cached"),
                Some(&formula),
                None,
                &sst,
                false,
            ),
            CellValue::Formula {
                expr: "A1".to_string(),
                result: Some(Box::new(CellValue::String("+cached".to_string()))),
            }
        );
    }

    #[test]
    fn test_get_rows_with_inline_string() {
        let mut ws = WorksheetXml::default();
        ws.sheet_data = SheetData {
            rows: vec![Row {
                r: 1,
                cells: vec![Cell {
                    r: "A1".try_into().unwrap(),
                    col: 1,
                    t: CellTypeTag::InlineString,
                    is: Some(Box::new(sheetkit_xml::worksheet::InlineString {
                        t: Some("inline text".to_string()),
                        ..Default::default()
                    })),
                    ..Default::default()
                }],
                ..Default::default()
            }],
        };

        let sst = SharedStringTable::new();
        let rows = get_rows(&ws, &sst, &[]).unwrap();
        assert_eq!(rows.len(), 1);
        assert_eq!(rows[0].1[0].1, CellValue::String("inline text".to_string()));
    }

    // -- set_row_style / get_row_style tests --

    #[test]
    fn test_get_row_style_default_is_zero() {
        let ws = WorksheetXml::default();
        assert_eq!(get_row_style(&ws, 1), 0);
    }

    #[test]
    fn test_get_row_style_nonexistent_row_is_zero() {
        let ws = sample_ws();
        assert_eq!(get_row_style(&ws, 99), 0);
    }

    #[test]
    fn test_set_row_style_applies_style() {
        let mut ws = sample_ws();
        set_row_style(&mut ws, 1, 5).unwrap();

        let row = ws.sheet_data.rows.iter().find(|r| r.r == 1).unwrap();
        assert_eq!(row.s, Some(5));
        assert_eq!(row.custom_format, Some(true));
    }

    #[test]
    fn test_set_row_style_applies_to_existing_cells() {
        let mut ws = sample_ws();
        set_row_style(&mut ws, 1, 3).unwrap();

        let row = ws.sheet_data.rows.iter().find(|r| r.r == 1).unwrap();
        for cell in &row.cells {
            assert_eq!(cell.s, Some(3));
        }
    }

    #[test]
    fn test_get_row_style_after_set() {
        let mut ws = sample_ws();
        set_row_style(&mut ws, 2, 7).unwrap();
        assert_eq!(get_row_style(&ws, 2), 7);
    }

    #[test]
    fn test_set_row_style_creates_row_if_missing() {
        let mut ws = WorksheetXml::default();
        set_row_style(&mut ws, 5, 2).unwrap();

        assert_eq!(ws.sheet_data.rows.len(), 1);
        assert_eq!(ws.sheet_data.rows[0].r, 5);
        assert_eq!(ws.sheet_data.rows[0].s, Some(2));
    }

    #[test]
    fn test_set_row_style_zero_clears_custom_format() {
        let mut ws = sample_ws();
        set_row_style(&mut ws, 1, 5).unwrap();
        set_row_style(&mut ws, 1, 0).unwrap();

        let row = ws.sheet_data.rows.iter().find(|r| r.r == 1).unwrap();
        assert_eq!(row.s, Some(0));
        assert_eq!(row.custom_format, None);
    }

    #[test]
    fn test_set_row_style_row_zero_returns_error() {
        let mut ws = WorksheetXml::default();
        let result = set_row_style(&mut ws, 0, 1);
        assert!(result.is_err());
    }

    fn single_cell_sheet(cell: Cell) -> WorksheetXml {
        let mut ws = WorksheetXml::default();
        ws.sheet_data = SheetData {
            rows: vec![Row {
                r: 1,
                cells: vec![cell],
                ..Default::default()
            }],
        };
        ws
    }

    fn value_cell(t: CellTypeTag, v: &str) -> Cell {
        Cell {
            r: "A1".try_into().unwrap(),
            col: 1,
            t,
            v: Some(v.to_string()),
            ..Default::default()
        }
    }

    #[test]
    fn get_rows_rejects_values_the_cell_api_rejects() {
        let sst = SharedStringTable::new();
        for (t, v) in [
            (CellTypeTag::None, "NaN"),
            (CellTypeTag::Number, "inf"),
            (CellTypeTag::None, "1e999"),
            (CellTypeTag::None, "abc"),
            (CellTypeTag::SharedString, "0"),
            (CellTypeTag::SharedString, "-1"),
            (CellTypeTag::Date, "NaN"),
        ] {
            let ws = single_cell_sheet(value_cell(t, v));
            assert!(get_rows(&ws, &sst, &[]).is_err(), "{t:?} {v}");
            assert_eq!(
                parse_cell_type_value(t, Some(v), None, None, &sst, false),
                CellValue::Empty
            );
        }
    }

    #[test]
    fn inline_rich_text_is_visible_text() {
        let sst = SharedStringTable::new();
        let run = |text: &str| sheetkit_xml::shared_strings::R {
            t: sheetkit_xml::shared_strings::T {
                xml_space: None,
                value: text.to_string(),
            },
            ..Default::default()
        };
        let mut cell = value_cell(CellTypeTag::InlineString, "ignored");
        cell.v = None;
        cell.is = Some(Box::new(sheetkit_xml::worksheet::InlineString {
            t: Some("lead".to_string()),
            r: vec![run("-rich"), run("-inline")],
            ..Default::default()
        }));
        let ws = single_cell_sheet(cell.clone());
        let rows = get_rows(&ws, &sst, &[]).unwrap();
        assert_eq!(
            rows[0].1[0].1,
            CellValue::String("lead-rich-inline".to_string())
        );
        assert_eq!(
            cell_cloned_payload_bytes(&cell, &sst),
            "lead-rich-inline".len() as u64
        );
    }

    /// Copy of the classification as it was before the single-pass rewrite,
    /// kept as the reference the current code must match exactly.
    mod reference {
        use std::borrow::Cow;

        use sheetkit_xml::worksheet::CellTypeTag;

        use super::super::CellScalar;
        use crate::cell::CellValue;
        use crate::error::{Error, Result};
        use crate::sst::SharedStringTable;

        pub(super) fn resolve_sst_value(sst: &SharedStringTable, index: &str) -> CellValue {
            match shared_string_index(sst, index) {
                Ok(idx) => CellValue::String(sst.get(idx).unwrap_or("").to_string()),
                Err(_) => CellValue::Empty,
            }
        }

        pub(super) fn classify_cell_value(
            cell_type: CellTypeTag,
            value: Option<&str>,
            formula: Option<String>,
            inline_text: Option<Cow<'_, str>>,
            sst: &SharedStringTable,
            promote_number_to_date: bool,
        ) -> Result<CellValue> {
            let scalar =
                classify_cell_scalar(cell_type, value, inline_text, sst, promote_number_to_date);
            if let Some(expr) = formula {
                let result = match scalar {
                    Ok(CellScalar::Empty) | Err(_) => None,
                    Ok(scalar) => Some(Box::new(scalar.into_cell_value())),
                };
                return Ok(CellValue::Formula { expr, result });
            }
            scalar.map(CellScalar::into_cell_value)
        }

        pub(super) fn classify_cell_scalar<'a>(
            cell_type: CellTypeTag,
            value: Option<&'a str>,
            inline_text: Option<Cow<'a, str>>,
            sst: &'a SharedStringTable,
            promote_number_to_date: bool,
        ) -> Result<CellScalar<'a>> {
            if cell_type == CellTypeTag::InlineString {
                return Ok(CellScalar::Text(
                    inline_text.unwrap_or(Cow::Borrowed(value.unwrap_or(""))),
                ));
            }
            let Some(value) = value else {
                return Ok(CellScalar::Empty);
            };
            match cell_type {
                CellTypeTag::Boolean => Ok(CellScalar::Bool(parse_cell_bool(value))),
                CellTypeTag::Error => Ok(if crate::output::is_excel_error_token(value) {
                    CellScalar::Error(value)
                } else {
                    CellScalar::Text(Cow::Borrowed(value))
                }),
                CellTypeTag::FormulaString | CellTypeTag::InlineString => {
                    Ok(CellScalar::Text(Cow::Borrowed(value)))
                }
                _ if trim_xml_whitespace(value).is_empty() => Ok(CellScalar::Empty),
                CellTypeTag::SharedString => {
                    let index = shared_string_index(sst, value)?;
                    Ok(CellScalar::SharedString {
                        index,
                        text: sst.get(index).unwrap_or(""),
                    })
                }
                CellTypeTag::Date => Ok(CellScalar::Date(parse_date_cell_value(value)?)),
                CellTypeTag::None | CellTypeTag::Number => {
                    let number = parse_cell_number(value)?;
                    Ok(if promote_number_to_date {
                        CellScalar::Date(number)
                    } else {
                        CellScalar::Number(number)
                    })
                }
            }
        }

        pub(super) fn trim_xml_whitespace(value: &str) -> &str {
            value.trim_matches(|c| matches!(c, ' ' | '\t' | '\r' | '\n'))
        }

        fn parse_cell_number(value: &str) -> Result<f64> {
            match trim_xml_whitespace(value).parse::<f64>() {
                Ok(number) if number.is_finite() => Ok(number),
                _ => Err(Error::Internal(format!("invalid number: {value}"))),
            }
        }

        fn parse_cell_bool(value: &str) -> bool {
            let value = trim_xml_whitespace(value);
            value == "1" || value.eq_ignore_ascii_case("true")
        }

        fn shared_string_index(sst: &SharedStringTable, value: &str) -> Result<usize> {
            let index: usize = trim_xml_whitespace(value)
                .parse()
                .map_err(|_| Error::Internal(format!("invalid SST index: {value}")))?;
            if sst.get(index).is_none() {
                return Err(Error::Internal(format!("SST index {index} out of bounds")));
            }
            Ok(index)
        }

        fn parse_date_cell_value(value: &str) -> Result<f64> {
            let trimmed = trim_xml_whitespace(value);
            trimmed
                .parse::<f64>()
                .ok()
                .filter(|serial| serial.is_finite())
                .or_else(|| frozen_date_text_serial(trimmed))
                .ok_or_else(|| Error::Internal(format!("invalid ISO date cell value: {value}")))
        }

        /// Serial that SheetKit 1.0 (chrono 0.4.45) read from the date text
        /// of [`super::classification_inputs`], recorded with the differential
        /// harness against that release. It rejected every other input.
        fn frozen_date_text_serial(text: &str) -> Option<f64> {
            const ACCEPTED: &[(&str, f64)] = &[
                ("2024-01-01", 45_292.0),
                ("2024-01-01T10:00:00", 45_292.416_666_666_664),
                ("2024-01-01T10:00:00.250", 45_292.416_666_666_664),
                ("2024-01-01T10:00:00.1234567890123", 45_292.416_666_666_664),
                ("2024-01-01T23:59:60", 45_292.999_988_425_92),
                ("+00002024-1-1", 45_292.0),
                ("2024-\u{a0}1-01", 45_292.0),
                ("\u{a0}2024-01-01", 45_292.0),
                ("-10000-01-01", -4_346_385.0),
                ("-0-1-1", -693_960.0),
                ("+10000-01-01", 2_958_466.0),
                ("+10000-01-01T06:00:00", 2_958_466.25),
                ("+262142-12-31", 95_051_805.0),
                ("-262143-01-01", -96_439_724.0),
                ("2024-02-29", 45_351.0),
            ];
            ACCEPTED
                .iter()
                .find(|(input, _)| *input == text)
                .map(|&(_, serial)| serial)
        }
    }

    /// Inputs that exercise padding, emptiness, non-finite and overflowing
    /// numbers, malformed and boundary shared string indexes, dates, booleans,
    /// non-ASCII text, and whitespace that XML does not strip.
    fn classification_inputs(sst_len: usize) -> Vec<String> {
        let mut inputs: Vec<String> = [
            "",
            " ",
            "\t\r\n ",
            "\t1\r\n",
            "1",
            " 1 ",
            "1e999",
            "-1e999",
            "NaN",
            " NaN ",
            "inf",
            "-inf",
            "infinity",
            "-0",
            "0x1",
            "1 2",
            " 3 ",
            "-1",
            "+1",
            "1.5",
            "1.",
            ".5",
            "1e3",
            "1_000",
            "18446744073709551616",
            "1234567890123456789012345",
            "2024-01-01",
            " 2024-01-01T10:00:00 ",
            "2024-01-01T10:00:00.250",
            "2024-02-30",
            "2024-01-01 ",
            "2024-01-01T10:00:00.1234567890123",
            "2024-01-01T23:59:60",
            "2024-01-01T23:59:61",
            "2024-01-01T24:00:00",
            "2024-01-01T1:2:3.",
            "2024-01-01t10:00:00",
            "+00002024-1-1",
            "2024-\u{a0}1-01",
            "\u{a0}2024-01-01",
            "\u{200b}2024-01-01",
            "-10000-01-01",
            "-0-1-1",
            "+10000-01-01",
            "+10000-01-01T06:00:00",
            "10000-01-01",
            "+262142-12-31",
            "+262143-01-01",
            "-262143-01-01",
            "-262144-12-31",
            "2024-02-29",
            "2023-02-29",
            "6/1/+00002024",
            "true",
            " TRUE ",
            "True",
            "false",
            "0",
            "00",
            " 01 ",
            "é",
            " é ",
            "1é",
            "\u{a0}1",
            "1\u{a0}",
            "\u{b}1",
            "\u{c}1",
            "\u{2003}1",
            "#N/A",
            " #N/A",
            "#DIV/0!",
            "abc",
        ]
        .iter()
        .map(|input| (*input).to_string())
        .collect();
        for index in [sst_len, sst_len.saturating_sub(1)] {
            inputs.push(index.to_string());
            inputs.push(format!(" {index} "));
            inputs.push(format!("\n{index}\t"));
        }
        inputs
    }

    #[test]
    fn trim_matches_reference() {
        for input in classification_inputs(0)
            .into_iter()
            .chain(["\n", "\r", "\t", "a ", " a", "  ", "\u{a0}", "\u{85}"].map(String::from))
        {
            assert_eq!(
                trim_xml_whitespace(&input),
                reference::trim_xml_whitespace(&input),
                "{input:?}"
            );
        }
    }

    #[test]
    fn classify_matches_reference() {
        let mut sst = SharedStringTable::new();
        for text in ["alpha", "", " padded ", "omega"] {
            sst.add(text);
        }
        let sst_len = 4;
        assert!(sst.get(sst_len - 1).is_some() && sst.get(sst_len).is_none());
        let types = [
            CellTypeTag::None,
            CellTypeTag::SharedString,
            CellTypeTag::Number,
            CellTypeTag::Boolean,
            CellTypeTag::Error,
            CellTypeTag::InlineString,
            CellTypeTag::FormulaString,
            CellTypeTag::Date,
        ];
        let inputs = classification_inputs(sst_len);
        let values = inputs
            .iter()
            .map(|input| Some(input.as_str()))
            .chain([None]);
        let mut compared = 0usize;
        for value in values {
            if let Some(index) = value {
                assert_eq!(
                    resolve_sst_value(&sst, index),
                    reference::resolve_sst_value(&sst, index),
                    "{index:?}"
                );
            }
            for cell_type in types {
                for promote in [false, true] {
                    for inline in [None, Some("inline text")] {
                        let actual = classify_cell_scalar(
                            cell_type,
                            value,
                            inline.map(Cow::Borrowed),
                            &sst,
                            promote,
                            DateSerials::Api(DateSystem::V1900),
                        )
                        .map_err(|error| error.to_string());
                        let expected = reference::classify_cell_scalar(
                            cell_type,
                            value,
                            inline.map(Cow::Borrowed),
                            &sst,
                            promote,
                        )
                        .map_err(|error| error.to_string());
                        let context = format!("{cell_type:?} {value:?} {promote} {inline:?}");
                        assert_eq!(format!("{actual:?}"), format!("{expected:?}"), "{context}");
                        for formula in [None, Some("SUM(A1:A2)")] {
                            let actual = classify_cell_value(
                                cell_type,
                                value,
                                formula.map(String::from),
                                inline.map(Cow::Borrowed),
                                &sst,
                                promote,
                                DateSerials::Api(DateSystem::V1900),
                            )
                            .map_err(|error| error.to_string());
                            let expected = reference::classify_cell_value(
                                cell_type,
                                value,
                                formula.map(String::from),
                                inline.map(Cow::Borrowed),
                                &sst,
                                promote,
                            )
                            .map_err(|error| error.to_string());
                            assert_eq!(
                                format!("{actual:?}"),
                                format!("{expected:?}"),
                                "{context} {formula:?}"
                            );
                            compared += 1;
                        }
                    }
                }
            }
        }
        assert_eq!(compared, (inputs.len() + 1) * types.len() * 2 * 2 * 2);
    }

    #[test]
    fn resolve_matches_reference() {
        let mut sst = SharedStringTable::new();
        for text in ["alpha", "", " padded ", "omega"] {
            sst.add(text);
        }
        let style_is_date = [false, true];
        let types = [
            CellTypeTag::None,
            CellTypeTag::SharedString,
            CellTypeTag::Number,
            CellTypeTag::Boolean,
            CellTypeTag::Error,
            CellTypeTag::InlineString,
            CellTypeTag::FormulaString,
            CellTypeTag::Date,
        ];
        let formulas = [
            None,
            Some(sheetkit_xml::worksheet::CellFormula {
                value: Some("SUM(A1:A2)".to_string()),
                ..Default::default()
            }),
            Some(sheetkit_xml::worksheet::CellFormula {
                ..Default::default()
            }),
        ];
        let inlines = [
            None,
            Some(sheetkit_xml::worksheet::InlineString {
                t: Some("inline text".to_string()),
                ..Default::default()
            }),
        ];
        let inputs = classification_inputs(4);
        let values = inputs
            .iter()
            .map(|input| Some(input.as_str()))
            .chain([None]);
        let mut compared = 0usize;
        for value in values {
            for cell_type in types {
                for style in [None, Some(0), Some(1), Some(7)] {
                    for formula in &formulas {
                        for inline in &inlines {
                            let cell = Cell {
                                r: "A1".try_into().unwrap(),
                                col: 1,
                                s: style,
                                t: cell_type,
                                v: value.map(String::from),
                                f: formula.clone().map(Box::new),
                                is: inline.clone().map(Box::new),
                                ..Default::default()
                            };
                            let promote = style
                                .and_then(|idx| style_is_date.get(idx as usize).copied())
                                .unwrap_or(false);
                            let inline_text = if cell_type == CellTypeTag::InlineString {
                                inline.as_ref().map(inline_string_text)
                            } else {
                                None
                            };
                            let expected = reference::classify_cell_value(
                                cell_type,
                                value,
                                formula
                                    .as_ref()
                                    .map(|f| f.value.clone().unwrap_or_default()),
                                inline_text,
                                &sst,
                                promote,
                            )
                            .map_err(|error| error.to_string());
                            let actual = try_resolve_cell_value(&cell, &sst, &style_is_date)
                                .map_err(|error| error.to_string());
                            let context = format!("{cell:?}");
                            assert_eq!(format!("{actual:?}"), format!("{expected:?}"), "{context}");
                            assert_eq!(
                                format!("{:?}", resolve_cell_value(&cell, &sst, &style_is_date)),
                                format!("{:?}", expected.unwrap_or(CellValue::Empty)),
                                "{context}"
                            );
                            compared += 1;
                        }
                    }
                }
            }
        }
        assert_eq!(compared, (inputs.len() + 1) * types.len() * 4 * 3 * 2);
    }
}
