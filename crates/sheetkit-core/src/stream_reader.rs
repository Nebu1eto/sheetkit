//! Forward-only streaming worksheet reader.
//!
//! [`SheetStreamReader`] reads worksheet XML row-by-row using event-driven
//! parsing (`quick_xml::Reader`) without materializing the full DOM. This
//! enables processing large worksheets with bounded memory by reading rows
//! in batches.
//!
//! Shared string indices are resolved through a reference to the workbook's
//! [`SharedStringTable`]. Cell types (string, number, boolean, date, formula,
//! error, inline string) are handled according to the OOXML specification.

use std::borrow::Cow;
use std::fs::File;
use std::io::{BufRead, Read};

use quick_xml::events::Event;
use quick_xml::name::QName;
use sheetkit_xml::cell_ref::{parse_a1_reference, CellRefError};
use sheetkit_xml::worksheet::CellTypeTag;

use crate::cell::CellValue;
use crate::error::{Error, Result};
use crate::resource::{
    ResourceCategory, ResourceDimension, ResourceLimitError, ResourceOperation, ResourceStage,
};
use crate::sst::SharedStringTable;
use crate::utils::constants::{MAX_COLUMNS, MAX_ROWS};
use crate::workbook::open_options::DateInterpretation;

/// Maximum number of rows returned by one streaming-reader batch.
pub const MAX_STREAM_BATCH_ROWS: usize = 100_000;

/// Workbook-owned input used by [`crate::workbook::Workbook::open_sheet_reader`].
///
/// Clean in-memory XML is borrowed directly. Package-backed or dirty XML is
/// read through an anonymous disk spool so reader construction never needs a
/// second sheet-sized allocation.
#[doc(hidden)]
pub enum SheetReaderInput<'a> {
    Borrowed(std::io::Cursor<&'a [u8]>),
    Spool(std::io::BufReader<File>),
}

impl Read for SheetReaderInput<'_> {
    fn read(&mut self, buffer: &mut [u8]) -> std::io::Result<usize> {
        match self {
            Self::Borrowed(reader) => reader.read(buffer),
            Self::Spool(reader) => reader.read(buffer),
        }
    }
}

impl BufRead for SheetReaderInput<'_> {
    fn fill_buf(&mut self) -> std::io::Result<&[u8]> {
        match self {
            Self::Borrowed(reader) => reader.fill_buf(),
            Self::Spool(reader) => reader.fill_buf(),
        }
    }

    fn consume(&mut self, amount: usize) {
        match self {
            Self::Borrowed(reader) => reader.consume(amount),
            Self::Spool(reader) => reader.consume(amount),
        }
    }
}

enum OwnedSheetReaderInput {
    Spool(std::io::BufReader<File>),
}

impl Read for OwnedSheetReaderInput {
    fn read(&mut self, buffer: &mut [u8]) -> std::io::Result<usize> {
        match self {
            Self::Spool(reader) => reader.read(buffer),
        }
    }
}

impl BufRead for OwnedSheetReaderInput {
    fn fill_buf(&mut self) -> std::io::Result<&[u8]> {
        match self {
            Self::Spool(reader) => reader.fill_buf(),
        }
    }

    fn consume(&mut self, amount: usize) {
        match self {
            Self::Spool(reader) => reader.consume(amount),
        }
    }
}

/// A single row produced by the streaming reader.
#[derive(Debug, Clone, PartialEq)]
pub struct StreamRow {
    /// 1-based row number.
    pub row_number: u32,
    /// Cells in this row as (1-based column index, value) pairs.
    pub cells: Vec<(u32, CellValue)>,
}

/// Forward-only streaming reader for worksheet XML.
///
/// Reads rows in batches without deserializing the entire worksheet into
/// memory. The reader borrows the shared string table for resolving string
/// cell references.
pub struct SheetStreamReader<'a, R: BufRead> {
    reader: quick_xml::Reader<R>,
    sst: &'a SharedStringTable,
    done: bool,
    row_limit: Option<u32>,
    rows_emitted: u32,
    date_interpretation: DateInterpretation,
    style_is_date: Vec<bool>,
    last_row_number: u32,
    depth: u32,
    in_sheet_data: bool,
    failed: bool,
    buffers: EventBuffers,
}

impl<'a, R: BufRead> SheetStreamReader<'a, R> {
    /// Create a new streaming reader over the given `BufRead` source.
    ///
    /// `sst` is a reference to the shared string table for resolving
    /// shared string cell values. Optional configuration (row limit, date
    /// interpretation) is applied via the builder methods.
    pub fn new(source: R, sst: &'a SharedStringTable) -> Self {
        let mut reader = quick_xml::Reader::from_reader(source);
        reader.config_mut().trim_text(false);
        Self {
            reader,
            sst,
            done: false,
            row_limit: None,
            rows_emitted: 0,
            date_interpretation: DateInterpretation::default(),
            style_is_date: Vec::new(),
            last_row_number: 0,
            depth: 0,
            in_sheet_data: false,
            failed: false,
            buffers: EventBuffers::default(),
        }
    }

    /// Cap the number of rows produced by this reader. `None` means no
    /// limit (the default).
    pub fn row_limit(mut self, limit: Option<u32>) -> Self {
        self.row_limit = limit;
        self
    }

    /// Configure how date-formatted number cells are interpreted.
    ///
    /// `style_is_date` is a per-style boolean produced by
    /// [`crate::style::compute_style_is_date`]; it is indexed by each
    /// cell's `s` attribute. Empty vectors are equivalent to "no style
    /// was a date format", which is the safe default.
    pub fn date_promotion(
        mut self,
        interpretation: DateInterpretation,
        style_is_date: Vec<bool>,
    ) -> Self {
        self.date_interpretation = interpretation;
        self.style_is_date = style_is_date;
        self
    }

    /// Returns `true` when `style_idx` refers to a style whose number
    /// format is a date format and the reader is configured with
    /// [`DateInterpretation::NumFmt`].
    fn should_promote_to_date(&self, style_idx: Option<u32>) -> bool {
        if !matches!(self.date_interpretation, DateInterpretation::NumFmt) {
            return false;
        }
        let idx = match style_idx {
            Some(i) => i as usize,
            None => return false,
        };
        self.style_is_date.get(idx).copied().unwrap_or(false)
    }

    /// Read the next batch of rows. Returns an empty `Vec` when there are no
    /// more rows to read.
    ///
    /// An invalid batch size is rejected without changing the reader. Any
    /// other error ends the stream: the reader stops at an unknown position
    /// inside the worksheet, so every later call returns an error too.
    pub fn next_batch(&mut self, batch_size: usize) -> Result<Vec<StreamRow>> {
        validate_stream_batch_size(batch_size)?;
        if self.failed {
            return Err(stopped_after_error());
        }
        let result = self.read_batch(batch_size);
        self.failed = result.is_err();
        result
    }

    fn read_batch(&mut self, batch_size: usize) -> Result<Vec<StreamRow>> {
        let mut rows = prepare_batch(batch_size)?;
        if self.done {
            return Ok(rows);
        }

        let mut buf = Vec::with_capacity(4096);

        loop {
            if rows.len() >= batch_size {
                break;
            }
            if let Some(limit) = self.row_limit {
                if self.rows_emitted >= limit {
                    self.done = true;
                    break;
                }
            }

            buf.clear();
            match self
                .reader
                .read_event_into(&mut buf)
                .map_err(|e| Error::XmlParse(e.to_string()))?
            {
                // Only rows that are direct children of the root's sheetData
                // are worksheet rows, as in the typed reader.
                Event::Start(ref e)
                    if self.depth == 2 && self.in_sheet_data && is_element(e.name(), b"row") =>
                {
                    let row_number =
                        resolve_row_number(extract_row_number(e)?, self.last_row_number)?;
                    let row = self.parse_row_body(row_number)?;
                    self.last_row_number = row_number;
                    self.rows_emitted += 1;
                    if !row.cells.is_empty() {
                        rows.push(row);
                    }
                }
                Event::Start(ref e) => {
                    if self.depth == 1 && is_element(e.name(), b"sheetData") {
                        self.in_sheet_data = true;
                    }
                    self.depth = self.depth.saturating_add(1);
                }
                Event::End(_) => {
                    self.depth = self.depth.saturating_sub(1);
                    if self.depth <= 1 {
                        self.in_sheet_data = false;
                    }
                    if self.depth == 0 {
                        // Content after the root element is not worksheet data.
                        self.done = true;
                        break;
                    }
                }
                Event::Eof => {
                    self.done = true;
                    if self.depth > 0 {
                        return Err(unexpected_eof("worksheet"));
                    }
                    break;
                }
                _ => {}
            }
        }

        Ok(rows)
    }

    /// Returns `true` if there are potentially more rows to read.
    pub fn has_more(&self) -> bool {
        !self.done
    }

    /// Close the reader and release resources.
    pub fn close(self) {
        drop(self);
    }

    /// Parse the body of a `<row>` element (its child `<c>` elements) after
    /// the row number has been extracted from the opening tag.
    fn parse_row_body(&mut self, row_number: u32) -> Result<StreamRow> {
        let mut cells = Vec::new();
        let mut last_col = 0;
        let mut depth = 0u32;
        let mut buf = take_buffer(&mut self.buffers.row, 1024);

        loop {
            buf.clear();
            match self
                .reader
                .read_event_into(&mut buf)
                .map_err(|e| Error::XmlParse(e.to_string()))?
            {
                Event::Start(ref e) if depth == 0 && is_element(e.name(), b"c") => {
                    let (cell_ref, cell_type, style_idx) = extract_cell_attrs(e)?;
                    let col =
                        resolve_cell_column(cell_column_in_row(cell_ref, row_number)?, last_col)?;
                    let promote = self.should_promote_to_date(style_idx);
                    let cv = self.parse_cell_body(cell_type, promote)?;
                    last_col = col;
                    cells.push((col, cv));
                }
                Event::Empty(ref e) if depth == 0 && is_element(e.name(), b"c") => {
                    let (cell_ref, cell_type, style_idx) = extract_cell_attrs(e)?;
                    let col =
                        resolve_cell_column(cell_column_in_row(cell_ref, row_number)?, last_col)?;
                    let promote = self.should_promote_to_date(style_idx);
                    let cv = resolve_cell_value(self.sst, cell_type, None, None, None, promote)?;
                    last_col = col;
                    cells.push((col, cv));
                }
                Event::Start(_) => depth = depth.saturating_add(1),
                Event::End(_) => {
                    if depth == 0 {
                        break;
                    }
                    depth -= 1;
                }
                Event::Eof => {
                    self.done = true;
                    return Err(unexpected_eof("row"));
                }
                _ => {}
            }
        }

        restore_buffer(&mut self.buffers.row, buf);
        Ok(StreamRow { row_number, cells })
    }

    /// Parse the body of a `<c>` element (its child `<v>`, `<f>`, `<is>`
    /// elements) after the cell attributes have been extracted.
    fn parse_cell_body(
        &mut self,
        cell_type: CellTypeTag,
        promote_to_date: bool,
    ) -> Result<CellValue> {
        let mut value_text: Option<String> = None;
        let mut formula_text: Option<String> = None;
        let mut inline_string: Option<String> = None;
        let mut buf = take_buffer(&mut self.buffers.cell, 512);
        // Depth below <c>. Inline text is read from <is><t> (depth 1) and
        // <is><r><t> (depth 2); phonetic runs and other markup are skipped.
        let mut depth = 0u32;
        let mut in_is = false;
        let mut in_run = false;

        loop {
            buf.clear();
            match self
                .reader
                .read_event_into(&mut buf)
                .map_err(|e| Error::XmlParse(e.to_string()))?
            {
                Event::Start(ref e) => {
                    let local = e.local_name();
                    let local = local.as_ref();
                    if depth == 0 && local == "v" {
                        reject_duplicate_child(value_text.is_some(), "v")?;
                        let mut value = std::mem::take(&mut self.buffers.value);
                        value.clear();
                        self.read_text_into(b"v", &mut value)?;
                        value_text = Some(value);
                    } else if depth == 0 && local == "f" {
                        reject_duplicate_child(formula_text.is_some(), "f")?;
                        formula_text = Some(self.read_text_content(b"f")?);
                    } else if local == "t" && in_is && (depth == 1 || (depth == 2 && in_run)) {
                        let t = self.read_text_content(b"t")?;
                        if let Some(ref mut is) = inline_string {
                            is.push_str(&sheetkit_xml::xstring::decode(&t));
                        }
                    } else {
                        if depth == 0 && local == "is" {
                            reject_duplicate_child(inline_string.is_some(), "is")?;
                            in_is = true;
                            inline_string = Some(String::new());
                        } else if depth == 1 && in_is && local == "r" {
                            in_run = true;
                        }
                        depth = depth.saturating_add(1);
                    }
                }
                Event::Empty(ref e) if depth == 0 => {
                    let local = e.local_name();
                    if local.as_ref() == "v" {
                        reject_duplicate_child(value_text.is_some(), "v")?;
                        value_text = Some(String::new());
                    } else if local.as_ref() == "is" {
                        reject_duplicate_child(inline_string.is_some(), "is")?;
                        inline_string = Some(String::new());
                    }
                }
                Event::End(_) => {
                    if depth == 0 {
                        break;
                    }
                    depth -= 1;
                    if depth == 0 {
                        in_is = false;
                    } else if depth == 1 {
                        in_run = false;
                    }
                }
                Event::Eof => {
                    self.done = true;
                    return Err(unexpected_eof("cell"));
                }
                _ => {}
            }
        }

        restore_buffer(&mut self.buffers.cell, buf);
        let value = resolve_cell_value(
            self.sst,
            cell_type,
            value_text.as_deref(),
            formula_text,
            inline_string,
            promote_to_date,
        );
        if let Some(text) = value_text {
            if text.capacity() <= RETAINED_EVENT_BUFFER_BYTES {
                self.buffers.value = text;
            }
        }
        value
    }

    /// Read text content between an opening tag and its matching closing tag.
    fn read_text_content(&mut self, end_tag: &[u8]) -> Result<String> {
        let mut text = String::new();
        self.read_text_into(end_tag, &mut text)?;
        Ok(text)
    }

    /// Append the text content up to the closing tag of `end_tag` to `text`.
    fn read_text_into(&mut self, end_tag: &[u8], text: &mut String) -> Result<()> {
        let mut buf = take_buffer(&mut self.buffers.text, 256);
        loop {
            buf.clear();
            match self
                .reader
                .read_event_into(&mut buf)
                .map_err(|e| Error::XmlParse(e.to_string()))?
            {
                Event::Text(ref e) => text.push_str(&e.xml10_content()),
                Event::GeneralRef(ref e) => crate::utils::push_general_ref(text, e)
                    .map_err(|e| Error::XmlParse(e.to_string()))?,
                // CDATA is character data, exactly like escaped text.
                Event::CData(ref e) => text.push_str(&e.xml10_content()),
                // Value elements hold text only, so the next end tag closes
                // this element (the parser checks end tag names).
                Event::End(_) => break,
                Event::Start(_) | Event::Empty(_) => {
                    return Err(Error::XmlParse(format!(
                        "unexpected element inside <{}>",
                        String::from_utf8_lossy(end_tag)
                    )));
                }
                Event::Eof => {
                    self.done = true;
                    return Err(unexpected_eof("element"));
                }
                _ => {}
            }
        }
        restore_buffer(&mut self.buffers.text, buf);
        Ok(())
    }
}

/// Owning variant of [`SheetStreamReader`] for use in FFI contexts where
/// lifetime parameters are not supported (e.g., napi classes).
///
/// Stores its own copy of the shared string table and the XML byte source,
/// avoiding any borrowed references. The parsing logic delegates to the same
/// free functions used by the borrowed reader.
pub struct OwnedSheetStreamReader {
    reader: quick_xml::Reader<OwnedSheetReaderInput>,
    sst: SharedStringTable,
    done: bool,
    row_limit: Option<u32>,
    rows_emitted: u32,
    date_interpretation: DateInterpretation,
    style_is_date: Vec<bool>,
    last_row_number: u32,
    depth: u32,
    in_sheet_data: bool,
    failed: bool,
    buffers: EventBuffers,
}

impl OwnedSheetStreamReader {
    pub(crate) fn from_spool(file: File, sst: SharedStringTable) -> Self {
        Self::from_input(
            OwnedSheetReaderInput::Spool(std::io::BufReader::new(file)),
            sst,
        )
    }

    fn from_input(source: OwnedSheetReaderInput, sst: SharedStringTable) -> Self {
        let mut reader = quick_xml::Reader::from_reader(source);
        reader.config_mut().trim_text(false);
        Self {
            reader,
            sst,
            done: false,
            row_limit: None,
            rows_emitted: 0,
            date_interpretation: DateInterpretation::default(),
            style_is_date: Vec::new(),
            last_row_number: 0,
            depth: 0,
            in_sheet_data: false,
            failed: false,
            buffers: EventBuffers::default(),
        }
    }

    /// Cap the number of rows produced by this reader. `None` means no
    /// limit (the default).
    pub fn row_limit(mut self, limit: Option<u32>) -> Self {
        self.row_limit = limit;
        self
    }

    /// Configure how date-formatted number cells are interpreted.
    /// See [`SheetStreamReader::date_promotion`] for details.
    pub fn date_promotion(
        mut self,
        interpretation: DateInterpretation,
        style_is_date: Vec<bool>,
    ) -> Self {
        self.date_interpretation = interpretation;
        self.style_is_date = style_is_date;
        self
    }

    fn should_promote_to_date(&self, style_idx: Option<u32>) -> bool {
        if !matches!(self.date_interpretation, DateInterpretation::NumFmt) {
            return false;
        }
        let idx = match style_idx {
            Some(i) => i as usize,
            None => return false,
        };
        self.style_is_date.get(idx).copied().unwrap_or(false)
    }

    /// Read the next batch of rows. Returns an empty `Vec` when there are no
    /// more rows to read.
    ///
    /// An invalid batch size is rejected without changing the reader. Any
    /// other error ends the stream: the reader stops at an unknown position
    /// inside the worksheet, so every later call returns an error too.
    pub fn next_batch(&mut self, batch_size: usize) -> Result<Vec<StreamRow>> {
        validate_stream_batch_size(batch_size)?;
        if self.failed {
            return Err(stopped_after_error());
        }
        let result = self.read_batch(batch_size);
        self.failed = result.is_err();
        result
    }

    fn read_batch(&mut self, batch_size: usize) -> Result<Vec<StreamRow>> {
        let mut rows = prepare_batch(batch_size)?;
        if self.done {
            return Ok(rows);
        }

        let mut buf = Vec::with_capacity(4096);

        loop {
            if rows.len() >= batch_size {
                break;
            }
            if let Some(limit) = self.row_limit {
                if self.rows_emitted >= limit {
                    self.done = true;
                    break;
                }
            }

            buf.clear();
            match self
                .reader
                .read_event_into(&mut buf)
                .map_err(|e| Error::XmlParse(e.to_string()))?
            {
                // Only rows that are direct children of the root's sheetData
                // are worksheet rows, as in the typed reader.
                Event::Start(ref e)
                    if self.depth == 2 && self.in_sheet_data && is_element(e.name(), b"row") =>
                {
                    let row_number =
                        resolve_row_number(extract_row_number(e)?, self.last_row_number)?;
                    let row = self.parse_row_body(row_number)?;
                    self.last_row_number = row_number;
                    self.rows_emitted += 1;
                    if !row.cells.is_empty() {
                        rows.push(row);
                    }
                }
                Event::Start(ref e) => {
                    if self.depth == 1 && is_element(e.name(), b"sheetData") {
                        self.in_sheet_data = true;
                    }
                    self.depth = self.depth.saturating_add(1);
                }
                Event::End(_) => {
                    self.depth = self.depth.saturating_sub(1);
                    if self.depth <= 1 {
                        self.in_sheet_data = false;
                    }
                    if self.depth == 0 {
                        // Content after the root element is not worksheet data.
                        self.done = true;
                        break;
                    }
                }
                Event::Eof => {
                    self.done = true;
                    if self.depth > 0 {
                        return Err(unexpected_eof("worksheet"));
                    }
                    break;
                }
                _ => {}
            }
        }

        Ok(rows)
    }

    /// Returns `true` if there are potentially more rows to read.
    pub fn has_more(&self) -> bool {
        !self.done
    }

    /// Close the reader and release resources.
    pub fn close(self) {
        drop(self);
    }

    fn parse_row_body(&mut self, row_number: u32) -> Result<StreamRow> {
        let mut cells = Vec::new();
        let mut last_col = 0;
        let mut depth = 0u32;
        let mut buf = take_buffer(&mut self.buffers.row, 1024);

        loop {
            buf.clear();
            match self
                .reader
                .read_event_into(&mut buf)
                .map_err(|e| Error::XmlParse(e.to_string()))?
            {
                Event::Start(ref e) if depth == 0 && is_element(e.name(), b"c") => {
                    let (cell_ref, cell_type, style_idx) = extract_cell_attrs(e)?;
                    let col =
                        resolve_cell_column(cell_column_in_row(cell_ref, row_number)?, last_col)?;
                    let promote = self.should_promote_to_date(style_idx);
                    let cv = self.parse_cell_body(cell_type, promote)?;
                    last_col = col;
                    cells.push((col, cv));
                }
                Event::Empty(ref e) if depth == 0 && is_element(e.name(), b"c") => {
                    let (cell_ref, cell_type, style_idx) = extract_cell_attrs(e)?;
                    let col =
                        resolve_cell_column(cell_column_in_row(cell_ref, row_number)?, last_col)?;
                    let promote = self.should_promote_to_date(style_idx);
                    let cv = resolve_cell_value(&self.sst, cell_type, None, None, None, promote)?;
                    last_col = col;
                    cells.push((col, cv));
                }
                Event::Start(_) => depth = depth.saturating_add(1),
                Event::End(_) => {
                    if depth == 0 {
                        break;
                    }
                    depth -= 1;
                }
                Event::Eof => {
                    self.done = true;
                    return Err(unexpected_eof("row"));
                }
                _ => {}
            }
        }

        restore_buffer(&mut self.buffers.row, buf);
        Ok(StreamRow { row_number, cells })
    }

    fn parse_cell_body(
        &mut self,
        cell_type: CellTypeTag,
        promote_to_date: bool,
    ) -> Result<CellValue> {
        let mut value_text: Option<String> = None;
        let mut formula_text: Option<String> = None;
        let mut inline_string: Option<String> = None;
        let mut buf = take_buffer(&mut self.buffers.cell, 512);
        // Depth below <c>. Inline text is read from <is><t> (depth 1) and
        // <is><r><t> (depth 2); phonetic runs and other markup are skipped.
        let mut depth = 0u32;
        let mut in_is = false;
        let mut in_run = false;

        loop {
            buf.clear();
            match self
                .reader
                .read_event_into(&mut buf)
                .map_err(|e| Error::XmlParse(e.to_string()))?
            {
                Event::Start(ref e) => {
                    let local = e.local_name();
                    let local = local.as_ref();
                    if depth == 0 && local == "v" {
                        reject_duplicate_child(value_text.is_some(), "v")?;
                        let mut value = std::mem::take(&mut self.buffers.value);
                        value.clear();
                        self.read_text_into(b"v", &mut value)?;
                        value_text = Some(value);
                    } else if depth == 0 && local == "f" {
                        reject_duplicate_child(formula_text.is_some(), "f")?;
                        formula_text = Some(self.read_text_content(b"f")?);
                    } else if local == "t" && in_is && (depth == 1 || (depth == 2 && in_run)) {
                        let t = self.read_text_content(b"t")?;
                        if let Some(ref mut is) = inline_string {
                            is.push_str(&sheetkit_xml::xstring::decode(&t));
                        }
                    } else {
                        if depth == 0 && local == "is" {
                            reject_duplicate_child(inline_string.is_some(), "is")?;
                            in_is = true;
                            inline_string = Some(String::new());
                        } else if depth == 1 && in_is && local == "r" {
                            in_run = true;
                        }
                        depth = depth.saturating_add(1);
                    }
                }
                Event::Empty(ref e) if depth == 0 => {
                    let local = e.local_name();
                    if local.as_ref() == "v" {
                        reject_duplicate_child(value_text.is_some(), "v")?;
                        value_text = Some(String::new());
                    } else if local.as_ref() == "is" {
                        reject_duplicate_child(inline_string.is_some(), "is")?;
                        inline_string = Some(String::new());
                    }
                }
                Event::End(_) => {
                    if depth == 0 {
                        break;
                    }
                    depth -= 1;
                    if depth == 0 {
                        in_is = false;
                    } else if depth == 1 {
                        in_run = false;
                    }
                }
                Event::Eof => {
                    self.done = true;
                    return Err(unexpected_eof("cell"));
                }
                _ => {}
            }
        }

        restore_buffer(&mut self.buffers.cell, buf);
        let value = resolve_cell_value(
            &self.sst,
            cell_type,
            value_text.as_deref(),
            formula_text,
            inline_string,
            promote_to_date,
        );
        if let Some(text) = value_text {
            if text.capacity() <= RETAINED_EVENT_BUFFER_BYTES {
                self.buffers.value = text;
            }
        }
        value
    }

    fn read_text_content(&mut self, end_tag: &[u8]) -> Result<String> {
        let mut text = String::new();
        self.read_text_into(end_tag, &mut text)?;
        Ok(text)
    }

    /// Append the text content up to the closing tag of `end_tag` to `text`.
    fn read_text_into(&mut self, end_tag: &[u8], text: &mut String) -> Result<()> {
        let mut buf = take_buffer(&mut self.buffers.text, 256);
        loop {
            buf.clear();
            match self
                .reader
                .read_event_into(&mut buf)
                .map_err(|e| Error::XmlParse(e.to_string()))?
            {
                Event::Text(ref e) => text.push_str(&e.xml10_content()),
                Event::GeneralRef(ref e) => crate::utils::push_general_ref(text, e)
                    .map_err(|e| Error::XmlParse(e.to_string()))?,
                // CDATA is character data, exactly like escaped text.
                Event::CData(ref e) => text.push_str(&e.xml10_content()),
                // Value elements hold text only, so the next end tag closes
                // this element (the parser checks end tag names).
                Event::End(_) => break,
                Event::Start(_) | Event::Empty(_) => {
                    return Err(Error::XmlParse(format!(
                        "unexpected element inside <{}>",
                        String::from_utf8_lossy(end_tag)
                    )));
                }
                Event::Eof => {
                    self.done = true;
                    return Err(unexpected_eof("element"));
                }
                _ => {}
            }
        }
        restore_buffer(&mut self.buffers.text, buf);
        Ok(())
    }
}

/// Buffers a reader reuses for row, cell, and text events and for cell
/// values instead of allocating them for every call.
#[derive(Default)]
struct EventBuffers {
    row: Vec<u8>,
    cell: Vec<u8>,
    text: Vec<u8>,
    /// Text of a cell's `<v>` element.
    value: String,
}

/// Largest buffer kept for reuse; a buffer that grew past it for one large
/// event is released, as it was when buffers were not reused.
const RETAINED_EVENT_BUFFER_BYTES: usize = 64 * 1024;

/// Take the buffer in `slot`, empty, with at least `capacity` bytes.
fn take_buffer(slot: &mut Vec<u8>, capacity: usize) -> Vec<u8> {
    let mut buffer = std::mem::take(slot);
    buffer.clear();
    buffer.reserve(capacity);
    buffer
}

/// Put `buffer` back into `slot` for the next call unless it grew too large.
fn restore_buffer(slot: &mut Vec<u8>, buffer: Vec<u8>) {
    if buffer.capacity() <= RETAINED_EVENT_BUFFER_BYTES {
        *slot = buffer;
    }
}

fn prepare_batch(batch_size: usize) -> Result<Vec<StreamRow>> {
    let batch_size = validate_stream_batch_size(batch_size)?;
    let mut rows = Vec::new();
    rows.try_reserve_exact(batch_size)
        .map_err(|_| Error::Internal("stream batch allocation failed".to_string()))?;
    Ok(rows)
}

/// Validate one requested stream batch size against the shared finite policy.
///
/// Language bindings should call this before workbook lookup or reader state
/// changes so the exact same zero and upper boundaries apply everywhere.
pub fn validate_stream_batch_size(batch_size: usize) -> Result<usize> {
    validate_stream_batch_size_u64(u64::try_from(batch_size).unwrap_or(u64::MAX))
}

/// Validate a stream batch size given as `u64` against the same policy as
/// [`validate_stream_batch_size`], before it is narrowed to `usize`.
///
/// A binding on a 32-bit target calls this so a size above `usize::MAX`
/// reports the same resource-limit error, with the same observed value, as
/// on a 64-bit target. Returns the accepted size as `usize`.
pub fn validate_stream_batch_size_u64(batch_size: u64) -> Result<usize> {
    if batch_size == 0 {
        return Err(Error::InvalidArgument(
            "stream batch size must be greater than zero".to_string(),
        ));
    }

    let limit = MAX_STREAM_BATCH_ROWS as u64;
    if batch_size > limit {
        let Some(metadata) = ResourceLimitError::exceeded(
            ResourceOperation::StreamRead,
            ResourceCategory::Streaming,
            ResourceDimension::RowCount,
            limit,
            batch_size,
            Some(ResourceStage::Validate),
        ) else {
            return Err(Error::Internal(
                "invalid stream batch resource-limit state".to_string(),
            ));
        };
        return Err(Error::ResourceLimitExceeded(metadata));
    }
    // At most `MAX_STREAM_BATCH_ROWS`, which is a `usize`.
    usize::try_from(batch_size)
        .map_err(|_| Error::Internal("invalid stream batch size state".to_string()))
}

/// Return `true` when `name` has local part `local`, matching
/// `QName::local_name() == local` without scanning unprefixed names.
///
/// `local` must not contain `:`. The unprefixed form is a plain slice
/// comparison; only a name that ends with `:local` is scanned for an
/// earlier `:` so the first-colon split rule of `local_name()` is kept.
#[inline]
fn is_element(name: QName<'_>, local: &[u8]) -> bool {
    let name = name.as_ref().as_bytes();
    if name == local {
        return true;
    }
    let Some(prefix_len) = name.len().checked_sub(local.len() + 1) else {
        return false;
    };
    name[prefix_len] == b':'
        && &name[prefix_len + 1..] == local
        && !name[..prefix_len].contains(&b':')
}

/// Build the error returned by a streaming reader after an earlier error.
fn stopped_after_error() -> Error {
    Error::XmlParse("worksheet stream stopped after an earlier error".to_string())
}

/// Build the error returned when the worksheet XML ends inside an open
/// `<row>`, `<c>`, or value element.
fn unexpected_eof(context: &str) -> Error {
    Error::XmlParse(format!(
        "unexpected end of worksheet XML inside an open {context}"
    ))
}

/// Extract the `r` (row number) attribute from a `<row>` element.
///
/// Every attribute is checked, so malformed or duplicate attributes are
/// errors as in the typed reader, and values are unescaped.
fn extract_row_number(start: &quick_xml::events::BytesStart<'_>) -> Result<Option<u32>> {
    let mut row_number = None;
    for attr in start.attributes() {
        let attr = attr.map_err(|e| Error::XmlParse(e.to_string()))?;
        if attr.key == QName("r") {
            let val = quick_xml::escape::unescape(&attr.value)
                .map_err(|e| Error::XmlParse(e.to_string()))?;
            row_number = Some(
                val.parse::<u32>()
                    .map_err(|e| Error::XmlParse(format!("invalid row number: {e}")))?,
            );
        }
    }
    Ok(row_number)
}

fn resolve_row_number(explicit: Option<u32>, previous: u32) -> Result<u32> {
    let row = explicit.unwrap_or_else(|| previous.saturating_add(1));
    if row == 0 || row > MAX_ROWS || row <= previous {
        return Err(Error::XmlParse(format!(
            "invalid or out-of-order row number: {row}"
        )));
    }
    Ok(row)
}

fn resolve_cell_column(explicit: Option<u32>, previous: u32) -> Result<u32> {
    let col = explicit.unwrap_or_else(|| previous.saturating_add(1));
    if col == 0 || col > MAX_COLUMNS || col <= previous {
        return Err(Error::XmlParse(format!(
            "invalid or out-of-order column number: {col}"
        )));
    }
    Ok(col)
}

/// Attributes read from a `<c>` element: the reference as `(column, row)`,
/// the type, and the style index.
type CellAttrs = (Option<(u32, u32)>, CellTypeTag, Option<u32>);

/// Extract the cell reference (as `(column, row)`), type, and style index
/// from a `<c>` element.
///
/// Values are unescaped and parsed as the typed reader parses them: the
/// reference must be a canonical A1 reference, the type maps through
/// [`crate::row::cell_type_tag_from_attr`], and the style index must be an
/// integer. Malformed or duplicate attributes are errors.
fn extract_cell_attrs(start: &quick_xml::events::BytesStart<'_>) -> Result<CellAttrs> {
    let mut cell_ref: Option<(u32, u32)> = None;
    let mut cell_type = CellTypeTag::None;
    let mut style_idx: Option<u32> = None;

    for attr in start.attributes() {
        let attr = attr.map_err(|e| Error::XmlParse(e.to_string()))?;
        match attr.key {
            QName("r") | QName("t") | QName("s") => {}
            _ => continue,
        }
        let value =
            quick_xml::escape::unescape(&attr.value).map_err(|e| Error::XmlParse(e.to_string()))?;
        match attr.key {
            QName("r") => {
                let parsed = parse_a1_reference(&value)
                    .map_err(|e| Error::InvalidCellReference(e.to_string()))?;
                if !parsed.is_canonical() {
                    return Err(Error::InvalidCellReference(
                        CellRefError::NonCanonical.to_string(),
                    ));
                }
                cell_ref = Some((parsed.column(), parsed.row()));
            }
            QName("t") => cell_type = crate::row::cell_type_tag_from_attr(&value),
            _ => {
                style_idx = Some(
                    value
                        .parse::<u32>()
                        .map_err(|e| Error::XmlParse(format!("invalid style index: {e}")))?,
                );
            }
        }
    }

    Ok((cell_ref, cell_type, style_idx))
}

/// Return the column of an explicit cell reference after checking that it
/// names a cell in `row_number`, as the typed reader requires.
fn cell_column_in_row(cell_ref: Option<(u32, u32)>, row_number: u32) -> Result<Option<u32>> {
    match cell_ref {
        Some((_, row)) if row != row_number => Err(Error::InvalidCellReference(format!(
            "cell in row {row} does not belong to worksheet row {row_number}"
        ))),
        Some((col, _)) => Ok(Some(col)),
        None => Ok(None),
    }
}

/// Reject a second `<v>`, `<f>`, or `<is>` child of one cell, which the
/// typed reader reports as a duplicate field.
fn reject_duplicate_child(seen: bool, name: &str) -> Result<()> {
    if seen {
        return Err(Error::XmlParse(format!("duplicate <{name}> in a cell")));
    }
    Ok(())
}

/// Resolve cell type, value text, formula, and inline string into a `CellValue`
/// through the classification every read API shares
/// ([`crate::row::try_parse_cell_type_value`]).
///
/// `promote_to_date` turns numeric values (and numeric cached formula
/// results) into [`CellValue::Date`], used by the
/// [`DateInterpretation::NumFmt`] path of the streaming reader.
fn resolve_cell_value(
    sst: &SharedStringTable,
    cell_type: CellTypeTag,
    value_text: Option<&str>,
    formula_text: Option<String>,
    inline_string: Option<String>,
    promote_to_date: bool,
) -> Result<CellValue> {
    crate::row::classify_cell_value(
        cell_type,
        value_text,
        formula_text,
        inline_string.map(Cow::Owned),
        sst,
        promote_to_date,
    )
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Cursor;

    fn make_sst(strings: &[&str]) -> SharedStringTable {
        let mut sst = SharedStringTable::new();
        for s in strings {
            sst.add(s);
        }
        sst
    }

    fn worksheet_xml(sheet_data: &str) -> String {
        format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData>
{sheet_data}
</sheetData>
</worksheet>"#
        )
    }

    fn read_all(xml: &str, sst: &SharedStringTable, row_limit: Option<u32>) -> Vec<StreamRow> {
        let cursor = Cursor::new(xml.as_bytes().to_vec());
        let mut reader = SheetStreamReader::new(cursor, sst).row_limit(row_limit);
        let mut all = Vec::new();
        loop {
            let batch = reader.next_batch(100).unwrap();
            if batch.is_empty() {
                break;
            }
            all.extend(batch);
        }
        all
    }

    #[test]
    fn test_basic_batch_reading() {
        let sst = make_sst(&["Name", "Age"]);
        let xml = worksheet_xml(
            r#"
<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>
<row r="2"><c r="A2" t="s"><v>0</v></c><c r="B2"><v>30</v></c></row>
<row r="3"><c r="A3" t="s"><v>0</v></c><c r="B3"><v>25</v></c></row>
"#,
        );

        let cursor = Cursor::new(xml.as_bytes().to_vec());
        let mut reader = SheetStreamReader::new(cursor, &sst);

        let batch1 = reader.next_batch(2).unwrap();
        assert_eq!(batch1.len(), 2);
        assert!(reader.has_more());

        let batch2 = reader.next_batch(2).unwrap();
        assert_eq!(batch2.len(), 1);

        let batch3 = reader.next_batch(2).unwrap();
        assert!(batch3.is_empty());
        assert!(!reader.has_more());
    }

    #[test]
    fn test_sparse_rows() {
        let sst = SharedStringTable::new();
        let xml = worksheet_xml(
            r#"
<row r="1"><c r="A1"><v>1</v></c></row>
<row r="5"><c r="C5"><v>5</v></c></row>
<row r="100"><c r="A100"><v>100</v></c></row>
"#,
        );

        let rows = read_all(&xml, &sst, None);
        assert_eq!(rows.len(), 3);
        assert_eq!(rows[0].row_number, 1);
        assert_eq!(rows[1].row_number, 5);
        assert_eq!(rows[1].cells[0].0, 3);
        assert_eq!(rows[2].row_number, 100);
    }

    #[test]
    fn test_all_cell_types() {
        let sst = make_sst(&["Hello"]);
        let xml = worksheet_xml(
            r#"
<row r="1">
  <c r="A1" t="s"><v>0</v></c>
  <c r="B1"><v>42.5</v></c>
  <c r="C1" t="b"><v>1</v></c>
  <c r="D1" t="e"><v>#DIV/0!</v></c>
  <c r="E1" t="inlineStr"><is><t>Inline</t></is></c>
  <c r="F1" t="n"><v>99</v></c>
  <c r="G1" t="d"><v>45000</v></c>
</row>
"#,
        );

        let rows = read_all(&xml, &sst, None);
        assert_eq!(rows.len(), 1);
        let cells = &rows[0].cells;

        assert_eq!(cells[0], (1, CellValue::String("Hello".to_string())));
        assert_eq!(cells[1], (2, CellValue::Number(42.5)));
        assert_eq!(cells[2], (3, CellValue::Bool(true)));
        assert_eq!(cells[3], (4, CellValue::Error("#DIV/0!".to_string())));
        assert_eq!(cells[4], (5, CellValue::String("Inline".to_string())));
        assert_eq!(cells[5], (6, CellValue::Number(99.0)));
        assert_eq!(cells[6], (7, CellValue::Date(45000.0)));
    }

    #[test]
    fn test_boolean_false() {
        let sst = SharedStringTable::new();
        let xml = worksheet_xml(r#"<row r="1"><c r="A1" t="b"><v>0</v></c></row>"#);
        let rows = read_all(&xml, &sst, None);
        assert_eq!(rows[0].cells[0].1, CellValue::Bool(false));
    }

    #[test]
    fn test_shared_string_resolution() {
        let sst = make_sst(&["First", "Second", "Third"]);
        let xml = worksheet_xml(
            r#"
<row r="1">
  <c r="A1" t="s"><v>0</v></c>
  <c r="B1" t="s"><v>1</v></c>
  <c r="C1" t="s"><v>2</v></c>
</row>
"#,
        );

        let rows = read_all(&xml, &sst, None);
        assert_eq!(rows[0].cells[0].1, CellValue::String("First".to_string()));
        assert_eq!(rows[0].cells[1].1, CellValue::String("Second".to_string()));
        assert_eq!(rows[0].cells[2].1, CellValue::String("Third".to_string()));
    }

    #[test]
    fn test_shared_string_out_of_bounds() {
        let sst = make_sst(&["Only"]);
        let xml = worksheet_xml(r#"<row r="1"><c r="A1" t="s"><v>999</v></c></row>"#);

        let cursor = Cursor::new(xml.as_bytes().to_vec());
        let mut reader = SheetStreamReader::new(cursor, &sst);
        let result = reader.next_batch(10);
        assert!(result.is_err());
    }

    #[test]
    fn test_row_limit() {
        let sst = SharedStringTable::new();
        let xml = worksheet_xml(
            r#"
<row r="1"><c r="A1"><v>1</v></c></row>
<row r="2"><c r="A2"><v>2</v></c></row>
<row r="3"><c r="A3"><v>3</v></c></row>
<row r="4"><c r="A4"><v>4</v></c></row>
<row r="5"><c r="A5"><v>5</v></c></row>
"#,
        );

        let rows = read_all(&xml, &sst, Some(3));
        assert_eq!(rows.len(), 3);
        assert_eq!(rows[0].row_number, 1);
        assert_eq!(rows[2].row_number, 3);
    }

    #[test]
    fn test_row_limit_zero() {
        let sst = SharedStringTable::new();
        let xml = worksheet_xml(r#"<row r="1"><c r="A1"><v>1</v></c></row>"#);

        let rows = read_all(&xml, &sst, Some(0));
        assert!(rows.is_empty());
    }

    #[test]
    fn test_empty_sheet() {
        let sst = SharedStringTable::new();
        let xml = worksheet_xml("");

        let rows = read_all(&xml, &sst, None);
        assert!(rows.is_empty());
    }

    #[test]
    fn test_empty_rows_are_skipped() {
        let sst = SharedStringTable::new();
        let xml = worksheet_xml(
            r#"
<row r="1"></row>
<row r="2"><c r="A2"><v>42</v></c></row>
<row r="3"></row>
"#,
        );

        let rows = read_all(&xml, &sst, None);
        assert_eq!(rows.len(), 1);
        assert_eq!(rows[0].row_number, 2);
    }

    #[test]
    fn test_empty_rows_count_against_limit() {
        let sst = SharedStringTable::new();
        let xml = worksheet_xml(
            r#"
<row r="1"></row>
<row r="2"></row>
<row r="3"><c r="A3"><v>3</v></c></row>
<row r="4"><c r="A4"><v>4</v></c></row>
"#,
        );

        let rows = read_all(&xml, &sst, Some(2));
        assert!(
            rows.is_empty(),
            "with limit=2 and 2 empty rows, no data rows should be returned"
        );

        let rows2 = read_all(&xml, &sst, Some(3));
        assert_eq!(rows2.len(), 1);
        assert_eq!(rows2[0].row_number, 3);
    }

    #[test]
    fn test_formula_with_cached_number() {
        let sst = SharedStringTable::new();
        let xml = worksheet_xml(r#"<row r="1"><c r="A1"><f>SUM(B1:B10)</f><v>42</v></c></row>"#);

        let rows = read_all(&xml, &sst, None);
        match &rows[0].cells[0].1 {
            CellValue::Formula { expr, result } => {
                assert_eq!(expr, "SUM(B1:B10)");
                assert_eq!(result.as_deref(), Some(&CellValue::Number(42.0)));
            }
            other => panic!("expected Formula, got {:?}", other),
        }
    }

    #[test]
    fn test_formula_with_cached_string() {
        let sst = SharedStringTable::new();
        let xml = worksheet_xml(
            r#"<row r="1"><c r="A1" t="str"><f>CONCAT("a","b")</f><v>ab</v></c></row>"#,
        );

        let rows = read_all(&xml, &sst, None);
        match &rows[0].cells[0].1 {
            CellValue::Formula { expr, result } => {
                assert_eq!(expr, r#"CONCAT("a","b")"#);
                assert_eq!(
                    result.as_deref(),
                    Some(&CellValue::String("ab".to_string()))
                );
            }
            other => panic!("expected Formula, got {:?}", other),
        }
    }

    #[test]
    fn test_formula_with_cached_boolean() {
        let sst = SharedStringTable::new();
        let xml = worksheet_xml(r#"<row r="1"><c r="A1" t="b"><f>TRUE()</f><v>1</v></c></row>"#);

        let rows = read_all(&xml, &sst, None);
        match &rows[0].cells[0].1 {
            CellValue::Formula { expr, result } => {
                assert_eq!(expr, "TRUE()");
                assert_eq!(result.as_deref(), Some(&CellValue::Bool(true)));
            }
            other => panic!("expected Formula, got {:?}", other),
        }
    }

    #[test]
    fn test_formula_with_cached_error() {
        let sst = SharedStringTable::new();
        let xml = worksheet_xml(r#"<row r="1"><c r="A1" t="e"><f>1/0</f><v>#DIV/0!</v></c></row>"#);

        let rows = read_all(&xml, &sst, None);
        match &rows[0].cells[0].1 {
            CellValue::Formula { expr, result } => {
                assert_eq!(expr, "1/0");
                assert_eq!(
                    result.as_deref(),
                    Some(&CellValue::Error("#DIV/0!".to_string()))
                );
            }
            other => panic!("expected Formula, got {:?}", other),
        }
    }

    #[test]
    fn test_formula_without_cached_value() {
        let sst = SharedStringTable::new();
        let xml = worksheet_xml(r#"<row r="1"><c r="A1"><f>A2+A3</f></c></row>"#);

        let rows = read_all(&xml, &sst, None);
        match &rows[0].cells[0].1 {
            CellValue::Formula { expr, result } => {
                assert_eq!(expr, "A2+A3");
                assert!(result.is_none());
            }
            other => panic!("expected Formula, got {:?}", other),
        }
    }

    #[test]
    fn test_inline_string_with_rich_text_runs() {
        let sst = SharedStringTable::new();
        let xml = worksheet_xml(
            r#"<row r="1"><c r="A1" t="inlineStr"><is><r><t>Bold</t></r><r><t> Normal</t></r></is></c></row>"#,
        );

        let rows = read_all(&xml, &sst, None);
        assert_eq!(
            rows[0].cells[0].1,
            CellValue::String("Bold Normal".to_string())
        );
    }

    #[test]
    fn test_reader_close() {
        let sst = SharedStringTable::new();
        let xml = worksheet_xml(r#"<row r="1"><c r="A1"><v>1</v></c></row>"#);
        let cursor = Cursor::new(xml.as_bytes().to_vec());
        let reader = SheetStreamReader::new(cursor, &sst);
        reader.close();
    }

    #[test]
    fn test_reader_drop_without_reading_all() {
        let sst = SharedStringTable::new();
        let xml = worksheet_xml(
            r#"
<row r="1"><c r="A1"><v>1</v></c></row>
<row r="2"><c r="A2"><v>2</v></c></row>
"#,
        );
        let cursor = Cursor::new(xml.as_bytes().to_vec());
        let mut reader = SheetStreamReader::new(cursor, &sst);
        let batch = reader.next_batch(1).unwrap();
        assert_eq!(batch.len(), 1);
        drop(reader);
    }

    #[test]
    fn test_has_more_transitions() {
        let sst = SharedStringTable::new();
        let xml = worksheet_xml(r#"<row r="1"><c r="A1"><v>1</v></c></row>"#);

        let cursor = Cursor::new(xml.as_bytes().to_vec());
        let mut reader = SheetStreamReader::new(cursor, &sst);
        assert!(reader.has_more());

        let batch = reader.next_batch(100).unwrap();
        assert_eq!(batch.len(), 1);

        let batch2 = reader.next_batch(100).unwrap();
        assert!(batch2.is_empty());
        assert!(!reader.has_more());
    }

    #[test]
    fn test_batch_size_one() {
        let sst = SharedStringTable::new();
        let xml = worksheet_xml(
            r#"
<row r="1"><c r="A1"><v>1</v></c></row>
<row r="2"><c r="A2"><v>2</v></c></row>
<row r="3"><c r="A3"><v>3</v></c></row>
"#,
        );

        let cursor = Cursor::new(xml.as_bytes().to_vec());
        let mut reader = SheetStreamReader::new(cursor, &sst);

        for expected_row in 1..=3 {
            let batch = reader.next_batch(1).unwrap();
            assert_eq!(batch.len(), 1);
            assert_eq!(batch[0].row_number, expected_row);
        }

        let batch = reader.next_batch(1).unwrap();
        assert!(batch.is_empty());
    }

    #[test]
    fn test_cell_with_no_value() {
        let sst = SharedStringTable::new();
        let xml = worksheet_xml(r#"<row r="1"><c r="A1"></c><c r="B1"><v>42</v></c></row>"#);

        let rows = read_all(&xml, &sst, None);
        assert_eq!(rows[0].cells.len(), 2);
        assert_eq!(rows[0].cells[0].1, CellValue::Empty);
        assert_eq!(rows[0].cells[1].1, CellValue::Number(42.0));
    }

    #[test]
    fn test_self_closing_cell_element() {
        let sst = SharedStringTable::new();
        let xml = worksheet_xml(
            r#"<row r="1"><c r="A1"/><c r="B1"><v>42</v></c><c r="C1" t="b"/></row>"#,
        );

        let rows = read_all(&xml, &sst, None);
        assert_eq!(rows[0].cells.len(), 3);
        assert_eq!(rows[0].cells[0], (1, CellValue::Empty));
        assert_eq!(rows[0].cells[1], (2, CellValue::Number(42.0)));
        assert_eq!(rows[0].cells[2], (3, CellValue::Empty));
    }

    #[test]
    fn test_integration_with_saved_workbook() {
        let mut wb = crate::workbook::Workbook::new();
        wb.set_cell_value("Sheet1", "A1", "Name").unwrap();
        wb.set_cell_value("Sheet1", "B1", "Score").unwrap();
        wb.set_cell_value("Sheet1", "A2", "Alice").unwrap();
        wb.set_cell_value("Sheet1", "B2", 95.5f64).unwrap();
        wb.set_cell_value("Sheet1", "A3", "Bob").unwrap();
        wb.set_cell_value("Sheet1", "B3", 87.0f64).unwrap();

        let dir = tempfile::TempDir::new().unwrap();
        let path = dir.path().join("stream_reader_test.xlsx");
        wb.save(&path).unwrap();

        let wb2 = crate::workbook::Workbook::open_with_options(
            &path,
            &crate::workbook::OpenOptions::new().read_mode(crate::workbook::ReadMode::Lazy),
        )
        .unwrap();

        let mut reader = wb2.open_sheet_reader("Sheet1").unwrap();
        let rows = reader.next_batch(100).unwrap();

        assert_eq!(rows.len(), 3);
        assert_eq!(rows[0].row_number, 1);
        assert_eq!(rows[0].cells[0].1, CellValue::String("Name".to_string()));
        assert_eq!(rows[0].cells[1].1, CellValue::String("Score".to_string()));
        assert_eq!(rows[1].cells[0].1, CellValue::String("Alice".to_string()));
        assert_eq!(rows[1].cells[1].1, CellValue::Number(95.5));
        assert_eq!(rows[2].cells[0].1, CellValue::String("Bob".to_string()));
        assert_eq!(rows[2].cells[1].1, CellValue::Number(87.0));
    }

    #[test]
    fn test_integration_with_row_limit() {
        let mut wb = crate::workbook::Workbook::new();
        for i in 1..=10 {
            let cell = format!("A{i}");
            wb.set_cell_value("Sheet1", &cell, i as f64).unwrap();
        }

        let dir = tempfile::TempDir::new().unwrap();
        let path = dir.path().join("stream_limit_test.xlsx");
        wb.save(&path).unwrap();

        let wb2 = crate::workbook::Workbook::open_with_options(
            &path,
            &crate::workbook::OpenOptions::new()
                .read_mode(crate::workbook::ReadMode::Lazy)
                .sheet_rows(5),
        )
        .unwrap();

        let mut reader = wb2.open_sheet_reader("Sheet1").unwrap();
        let mut all_rows = Vec::new();
        loop {
            let batch = reader.next_batch(3).unwrap();
            if batch.is_empty() {
                break;
            }
            all_rows.extend(batch);
        }

        assert_eq!(all_rows.len(), 5);
        assert_eq!(all_rows[4].row_number, 5);
    }

    #[test]
    fn test_integration_sheet_not_found() {
        let wb = crate::workbook::Workbook::new();
        let result = wb.open_sheet_reader("NonExistent");
        assert!(result.is_err());
    }

    /// End-to-end date interpretation test harness. Builds a workbook with
    /// mixed styled cells, saves it, reopens under both policies, and lets
    /// the caller assert on the returned cell values.
    fn write_mixed_style_workbook(path: &std::path::Path) {
        use crate::style::{builtin_num_fmts, NumFmtStyle, Style};
        let mut wb = crate::workbook::Workbook::new();
        let builtin_date_style = wb
            .add_style(&Style {
                num_fmt: Some(NumFmtStyle::Builtin(builtin_num_fmts::DATE_MDY)),
                ..Style::default()
            })
            .unwrap();
        let custom_date_style = wb
            .add_style(&Style {
                num_fmt: Some(NumFmtStyle::Custom("yyyy-mm-dd hh:mm".to_string())),
                ..Style::default()
            })
            .unwrap();
        let decimal_style = wb
            .add_style(&Style {
                num_fmt: Some(NumFmtStyle::Builtin(builtin_num_fmts::DECIMAL_2)),
                ..Style::default()
            })
            .unwrap();

        // A1: number + built-in date format.
        wb.set_cell_value("Sheet1", "A1", 46127.0_f64).unwrap();
        wb.set_cell_style("Sheet1", "A1", builtin_date_style)
            .unwrap();
        // B1: number + custom date-like format.
        wb.set_cell_value("Sheet1", "B1", 46127.9993_f64).unwrap();
        wb.set_cell_style("Sheet1", "B1", custom_date_style)
            .unwrap();
        // C1: number + non-date format (decimal 2).
        wb.set_cell_value("Sheet1", "C1", 2.5_f64).unwrap();
        wb.set_cell_style("Sheet1", "C1", decimal_style).unwrap();
        // D1: number with no explicit style.
        wb.set_cell_value("Sheet1", "D1", 42.0_f64).unwrap();

        wb.save(path).unwrap();
    }

    #[test]
    fn test_integration_date_interpretation_cell_type_opt_in() {
        let dir = tempfile::TempDir::new().unwrap();
        let path = dir.path().join("dates_cell_type.xlsx");
        write_mixed_style_workbook(&path);

        // Explicitly opt into spec-literal interpretation; the default is
        // `NumFmt` so this has to be requested by the caller.
        let wb = crate::workbook::Workbook::open_with_options(
            &path,
            &crate::workbook::OpenOptions::new()
                .read_mode(crate::workbook::ReadMode::Lazy)
                .date_interpretation(crate::workbook::DateInterpretation::CellType),
        )
        .unwrap();
        let mut reader = wb.open_sheet_reader("Sheet1").unwrap();
        let rows = reader.next_batch(10).unwrap();

        // All number cells remain Number when CellType is requested, regardless
        // of whether their style references a date format.
        assert_eq!(rows[0].cells[0].1, CellValue::Number(46127.0));
        match &rows[0].cells[1].1 {
            CellValue::Number(v) => assert!((*v - 46127.9993).abs() < 1e-9),
            other => panic!("expected Number, got {:?}", other),
        }
        assert_eq!(rows[0].cells[2].1, CellValue::Number(2.5));
        assert_eq!(rows[0].cells[3].1, CellValue::Number(42.0));
    }

    #[test]
    fn test_integration_date_interpretation_num_fmt_promotes_date_styles() {
        let dir = tempfile::TempDir::new().unwrap();
        let path = dir.path().join("dates_num_fmt.xlsx");
        write_mixed_style_workbook(&path);

        let wb = crate::workbook::Workbook::open_with_options(
            &path,
            &crate::workbook::OpenOptions::new()
                .read_mode(crate::workbook::ReadMode::Lazy)
                .date_interpretation(crate::workbook::DateInterpretation::NumFmt),
        )
        .unwrap();
        let mut reader = wb.open_sheet_reader("Sheet1").unwrap();
        let rows = reader.next_batch(10).unwrap();

        // A1: built-in date format → promoted to Date.
        assert_eq!(rows[0].cells[0].1, CellValue::Date(46127.0));
        // B1: custom date format code → promoted to Date.
        match &rows[0].cells[1].1 {
            CellValue::Date(v) => assert!((*v - 46127.9993).abs() < 1e-9),
            other => panic!("expected Date, got {:?}", other),
        }
        // C1: non-date format → stays Number.
        assert_eq!(rows[0].cells[2].1, CellValue::Number(2.5));
        // D1: no style → stays Number.
        assert_eq!(rows[0].cells[3].1, CellValue::Number(42.0));
    }

    #[test]
    fn test_infers_missing_row_and_cell_references() {
        let xml = worksheet_xml(
            r#"<row><c t="n"><v>1</v></c><c t="n"><v>2</v></c></row>
<row r="3"><c r="C3" t="n"><v>3</v></c><c t="n"><v>4</v></c></row>"#,
        );
        let rows = read_all(&xml, &make_sst(&[]), None);
        assert_eq!(rows[0].row_number, 1);
        assert_eq!(
            rows[0].cells,
            vec![(1, CellValue::Number(1.0)), (2, CellValue::Number(2.0))]
        );
        assert_eq!(rows[1].row_number, 3);
        assert_eq!(
            rows[1].cells,
            vec![(3, CellValue::Number(3.0)), (4, CellValue::Number(4.0))]
        );
    }

    #[test]
    fn test_rejects_out_of_order_or_out_of_bounds_inferred_positions() {
        let xml = worksheet_xml(r#"<row r="2"><c r="B2"/><c r="A2"/></row>"#);
        let cursor = Cursor::new(xml.into_bytes());
        let sst = make_sst(&[]);
        let mut reader = SheetStreamReader::new(cursor, &sst);
        assert!(matches!(reader.next_batch(1), Err(Error::XmlParse(_))));

        let xml = worksheet_xml(r#"<row r="1048577"><c r="A1048577"/></row>"#);
        let cursor = Cursor::new(xml.into_bytes());
        let sst = make_sst(&[]);
        let mut reader = SheetStreamReader::new(cursor, &sst);
        assert!(matches!(reader.next_batch(1), Err(Error::XmlParse(_))));
    }

    #[test]
    fn test_inline_strings_exclude_phonetic_runs() {
        let xml = worksheet_xml(
            r#"<row r="1"><c r="A1" t="inlineStr"><is><r><t>Base</t></r><rPh sb="0" eb="4"><t>phonetic</t></rPh><r><t> Text</t></r></is></c></row>"#,
        );
        let rows = read_all(&xml, &make_sst(&[]), None);
        assert_eq!(
            rows[0].cells[0],
            (1, CellValue::String("Base Text".to_string()))
        );
    }

    const PREFIXED_SHEET: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<x:sheetData>
<x:row r="1"><x:c r="A1" t="n"><x:v>1</x:v></x:c><x:c r="B1" t="inlineStr"><x:is><x:t>Hi</x:t></x:is></x:c><x:c r="C1"/></x:row>
<x:row r="2"><x:c r="A2"><x:v>2</x:v></x:c></x:row>
</x:sheetData>
</x:worksheet>"#;

    fn owned_reader_for(xml: &str) -> OwnedSheetStreamReader {
        use std::io::{Seek, Write};
        let mut file = tempfile::tempfile().unwrap();
        file.write_all(xml.as_bytes()).unwrap();
        file.seek(std::io::SeekFrom::Start(0)).unwrap();
        OwnedSheetStreamReader::from_spool(file, make_sst(&[]))
    }

    fn assert_prefixed_rows(rows: &[StreamRow]) {
        assert_eq!(rows.len(), 2);
        assert_eq!(rows[0].row_number, 1);
        assert_eq!(
            rows[0].cells,
            vec![
                (1, CellValue::Number(1.0)),
                (2, CellValue::String("Hi".to_string())),
                (3, CellValue::Empty),
            ]
        );
        assert_eq!(rows[1].cells, vec![(1, CellValue::Number(2.0))]);
    }

    #[test]
    fn is_element_matches_local_name_semantics() {
        let names: [&str; 10] = [
            "c", "x:c", "cc", "xc", ":c", "a:b:c", "row", "x:row", "r", "",
        ];
        for name in names {
            for local in [&b"c"[..], b"row"] {
                let qname = QName(name);
                assert_eq!(
                    is_element(qname, local),
                    qname.local_name().as_ref().as_bytes() == local,
                    "name {:?} local {:?}",
                    name,
                    String::from_utf8_lossy(local)
                );
            }
        }
    }

    #[test]
    fn reads_namespace_prefixed_worksheet() {
        let rows = read_all(PREFIXED_SHEET, &make_sst(&[]), None);
        assert_prefixed_rows(&rows);
    }

    #[test]
    fn owned_reader_reads_namespace_prefixed_worksheet() {
        let mut reader = owned_reader_for(PREFIXED_SHEET);
        let rows = reader.next_batch(100).unwrap();
        assert_prefixed_rows(&rows);
    }

    #[test]
    fn truncated_xml_inside_elements_is_an_error() {
        let truncations = [
            r#"<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c>"#,
            r#"<worksheet><sheetData><row r="1"><c r="A1"><v>1</v>"#,
            r#"<worksheet><sheetData><row r="1"><c r="A1"><v>1"#,
            r#"<worksheet><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>ab"#,
        ];
        for xml in truncations {
            let sst = make_sst(&[]);
            let mut reader = SheetStreamReader::new(Cursor::new(xml.as_bytes()), &sst);
            let result = reader.next_batch(100);
            assert!(
                matches!(result, Err(Error::XmlParse(_))),
                "borrowed reader accepted truncated XML {xml:?}: {result:?}"
            );

            let mut owned = owned_reader_for(xml);
            let result = owned.next_batch(100);
            assert!(
                matches!(result, Err(Error::XmlParse(_))),
                "owned reader accepted truncated XML {xml:?}: {result:?}"
            );
        }
    }

    #[test]
    fn reused_buffers_do_not_carry_text_between_cells() {
        let sst = make_sst(&["shared"]);
        let long = "x".repeat(RETAINED_EVENT_BUFFER_BYTES + 10);
        let xml = worksheet_xml(&format!(
            r#"
<row r="1"><c r="A1" t="str"><v>{long}</v></c><c r="B1"><v>7</v></c><c r="C1" t="str"><v/></c></row>
<row r="2"><c r="A2" t="s"><v>0</v></c><c r="B2" t="inlineStr"><is><t>in</t><r><t>line</t></r></is></c><c r="C2"><f>A1&amp;B1</f><v>8</v></c></row>
<row r="3"><c r="A3" t="str"><v>{long}</v></c><c r="B3" t="str"><v>a&lt;b</v></c><c r="C3"/></row>
<row r="4"><c r="A4"><v>1.5</v></c><c r="B4" t="b"><v>1</v></c><c r="C4" t="str"><v>tail</v></c></row>
"#
        ));
        let rows = read_both(&xml, &sst).unwrap();
        let expected: Vec<Vec<(u32, CellValue)>> = vec![
            vec![
                (1, CellValue::String(long.clone())),
                (2, CellValue::Number(7.0)),
                (3, CellValue::String(String::new())),
            ],
            vec![
                (1, CellValue::String("shared".to_string())),
                (2, CellValue::String("inline".to_string())),
                (
                    3,
                    CellValue::Formula {
                        expr: "A1&B1".to_string(),
                        result: Some(Box::new(CellValue::Number(8.0))),
                    },
                ),
            ],
            vec![
                (1, CellValue::String(long)),
                (2, CellValue::String("a<b".to_string())),
                (3, CellValue::Empty),
            ],
            vec![
                (1, CellValue::Number(1.5)),
                (2, CellValue::Bool(true)),
                (3, CellValue::String("tail".to_string())),
            ],
        ];
        let cells: Vec<Vec<(u32, CellValue)>> = rows.into_iter().map(|row| row.cells).collect();
        assert_eq!(cells, expected);
    }

    /// Read every row through both reader variants and require identical
    /// results.
    fn read_both(xml: &str, sst: &SharedStringTable) -> Result<Vec<StreamRow>> {
        let mut borrowed = SheetStreamReader::new(Cursor::new(xml.as_bytes()), sst);
        let mut owned = {
            use std::io::{Seek, Write};
            let mut file = tempfile::tempfile().unwrap();
            file.write_all(xml.as_bytes()).unwrap();
            file.seek(std::io::SeekFrom::Start(0)).unwrap();
            OwnedSheetStreamReader::from_spool(file, sst.clone_for_read())
        };
        let mut borrowed_rows = Vec::new();
        let mut owned_rows = Vec::new();
        let borrowed_result = loop {
            match borrowed.next_batch(2) {
                Ok(batch) if batch.is_empty() => break Ok(()),
                Ok(batch) => borrowed_rows.extend(batch),
                Err(error) => break Err(error),
            }
        };
        let owned_result = loop {
            match owned.next_batch(2) {
                Ok(batch) if batch.is_empty() => break Ok(()),
                Ok(batch) => owned_rows.extend(batch),
                Err(error) => break Err(error),
            }
        };
        assert_eq!(borrowed_result.is_ok(), owned_result.is_ok());
        borrowed_result.map(|()| {
            assert_eq!(borrowed_rows, owned_rows);
            borrowed_rows
        })
    }

    #[test]
    fn cdata_is_read_as_character_data() {
        let sst = make_sst(&[]);
        let xml = worksheet_xml(
            r#"<row r="1">
<c r="A1" t="inlineStr"><is><t>benign<![CDATA[-hidden]]></t></is></c>
<c r="B1" t="str"><v><![CDATA[cdata-str]]></v></c>
<c r="C1"><f>1+1<![CDATA[+HYPERLINK("http://evil")]]></f><v>2</v></c>
<c r="D1"><v><![CDATA[42]]></v></c>
</row>"#,
        );
        let rows = read_both(&xml, &sst).unwrap();
        assert_eq!(
            rows[0].cells,
            vec![
                (1, CellValue::String("benign-hidden".to_string())),
                (2, CellValue::String("cdata-str".to_string())),
                (
                    3,
                    CellValue::Formula {
                        expr: "1+1+HYPERLINK(\"http://evil\")".to_string(),
                        result: Some(Box::new(CellValue::Number(2.0))),
                    }
                ),
                (4, CellValue::Number(42.0)),
            ]
        );
    }

    #[test]
    fn escaped_attributes_are_unescaped() {
        let sst = make_sst(&["hello"]);
        let xml = worksheet_xml(
            r#"<row r="&#49;"><c r="A&#49;" t="&#115;"><v>0</v></c>
<c r="B1" t="inlineSt&#114;"><is><t>hidden</t></is></c><c r="C1" t="zz"><v>5</v></c></row>"#,
        );
        let rows = read_both(&xml, &sst).unwrap();
        assert_eq!(rows[0].row_number, 1);
        assert_eq!(
            rows[0].cells,
            vec![
                (1, CellValue::String("hello".to_string())),
                (2, CellValue::String("hidden".to_string())),
                (3, CellValue::Number(5.0)),
            ]
        );
    }

    #[test]
    fn only_rows_directly_under_sheet_data_are_read() {
        let sst = make_sst(&[]);
        let xml = r#"<worksheet><row r="5"><c r="A5"><v>5</v></c></row><sheetData>
<row r="1"><foo><row r="7"><c r="A7"><v>7</v></c></row></foo><c r="A1"><v>1</v></c></row>
<group><row r="8"><c r="A8"><v>8</v></c></row></group>
<row r="2"><c r="A2"><v>2</v></c></row>
</sheetData><extLst><ext><row r="9"><c r="A9"><v>9</v></c></row></ext></extLst></worksheet>
<worksheet><sheetData><row r="10"><c r="A10"><v>10</v></c></row></sheetData></worksheet>"#;
        let rows = read_both(xml, &sst).unwrap();
        let numbers: Vec<u32> = rows.iter().map(|row| row.row_number).collect();
        assert_eq!(numbers, vec![1, 2]);
        assert_eq!(rows[0].cells, vec![(1, CellValue::Number(1.0))]);
    }

    #[test]
    fn worksheet_truncated_between_rows_is_an_error() {
        let sst = make_sst(&[]);
        for xml in [
            r#"<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c></row>"#,
            r#"<worksheet><sheetData></sheetData>"#,
        ] {
            assert!(
                matches!(read_both(xml, &sst), Err(Error::XmlParse(_))),
                "{xml}"
            );
        }
    }

    #[test]
    fn structure_rejected_by_the_typed_reader_is_an_error() {
        let sst = make_sst(&[]);
        for body in [
            r#"<row r="1"><c r="A5"><v>1</v></c></row>"#,
            r#"<row r="1"><c r="a1"><v>1</v></c></row>"#,
            r#"<row r="1"><c r="$A$1"><v>1</v></c></row>"#,
            r#"<row r="1"><c r="A1" t="str" t="n"><v>1</v></c></row>"#,
            r#"<row r="1"><c r="A1" t=str><v>1</v></c></row>"#,
            r#"<row r="1" r="2"><c r="A1"><v>1</v></c></row>"#,
            r#"<row r="1"><c r="A1" s="x"><v>1</v></c></row>"#,
            r#"<row r="1"><c r="A1"><v>1<x>2</x>3</v></c></row>"#,
            r#"<row r="1"><c r="A1"><v>1</v><v>2</v></c></row>"#,
            r#"<row r="1"><c r="A1"><f>1</f><f>2</f></c></row>"#,
            r#"<row r="1"><c r="A1" t="inlineStr"><is><t>a</t></is><is><t>b</t></is></c></row>"#,
        ] {
            let result = read_both(&worksheet_xml(body), &sst);
            assert!(result.is_err(), "{body}: {result:?}");
        }
    }

    #[test]
    fn non_finite_numbers_are_invalid() {
        let sst = make_sst(&[]);
        for value in ["NaN", "nan", "inf", "-inf", "Infinity", "1e999", "-1e999"] {
            let xml = worksheet_xml(&format!(r#"<row r="1"><c r="A1"><v>{value}</v></c></row>"#));
            let result = read_both(&xml, &sst);
            assert!(
                matches!(&result, Err(Error::Internal(message)) if message.starts_with("invalid number")),
                "{value}: {result:?}"
            );
        }
        let xml = worksheet_xml(r#"<row r="1"><c r="A1"><f>1/0</f><v>NaN</v></c></row>"#);
        assert_eq!(
            read_both(&xml, &sst).unwrap()[0].cells,
            vec![(
                1,
                CellValue::Formula {
                    expr: "1/0".to_string(),
                    result: None,
                }
            )]
        );
    }

    #[test]
    fn inline_rich_text_skips_phonetic_runs_and_foreign_markup() {
        let sst = make_sst(&[]);
        let xml = worksheet_xml(
            r#"<row r="1"><c r="A1" t="inlineStr"><is><t>lead</t><r><rPr><b/></rPr><t>-run</t></r>
<rPh sb="0" eb="1"><t>PH</t></rPh><foo><t>hidden</t></foo></is></c></row>"#,
        );
        assert_eq!(
            read_both(&xml, &sst).unwrap()[0].cells,
            vec![(1, CellValue::String("lead-run".to_string()))]
        );
    }

    #[test]
    fn errors_end_the_stream() {
        let sst = make_sst(&[]);
        let xml = worksheet_xml(
            r#"<row r="1"><c r="A1"><v>NaN</v></c></row><row r="2"><c r="A2"><v>2</v></c></row>"#,
        );
        let mut borrowed = SheetStreamReader::new(Cursor::new(xml.as_bytes()), &sst);
        assert!(borrowed.next_batch(0).is_err());
        assert!(borrowed.next_batch(10).is_err());
        assert!(borrowed.next_batch(10).is_err());
        let mut owned = owned_reader_for(&xml);
        assert!(owned.next_batch(10).is_err());
        assert!(owned.next_batch(10).is_err());
    }
}
