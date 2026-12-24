//! Direct reader for worksheet parts (`xl/worksheets/sheet*.xml`).
//!
//! `sheetData` is read with quick-xml's low-level reader and turned into
//! rows and cells directly; everything else in the worksheet is copied into
//! small documents that quick-xml's serde deserializer parses. The result
//! is the [`WorksheetXml`] the serde deserializer produces for the whole
//! document, with the same errors, and the skipped-event budget applied per
//! scope as `docs/architecture.md` defines it. Once serde has accepted the
//! small documents, [`capture_into`] adds the content it ignores from them, and
//! from the few rows and cells that have such content; an error found there is
//! reported last.
//!
//! Multiple faults in one document are reported in document order with one
//! exception: worksheet elements before `sheetData` are parsed when
//! `sheetData` starts, so a syntax error located before `sheetData` is
//! found before an earlier value error. On the serde path `sheetData` is
//! parsed when it ends and the rest of the worksheet last.

use std::io::{self, BufRead, BufReader, BufWriter, Read, Seek, SeekFrom, Write};
use std::num::NonZeroUsize;
use std::sync::OnceLock;

use quick_xml::de::Deserializer;
use quick_xml::errors::IllFormedError;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::NamespaceResolver;
use quick_xml::{DeError, Reader, Writer, XmlVersion};
use serde::de::DeserializeOwned;
use serde::Deserialize;

use crate::raw::XmlFragment;
use crate::serde_emulation::{
    attr_value, attribute_hints, attribute_key, contains, declared_version, duplicate,
    is_push_point, is_xml_space, local_name, missing, parse_bool_option, parse_simple_str,
    push_reference, version_sensitive, visit_attributes, Ns, SkipBuffer, StopAt,
};
use crate::worksheet::{
    explicit_row_number, normalize_cell_value, Cell, CellFormula, CellMeta, CellTypeTag,
    CompactCellRef, InlineString, Row, SheetData, WorksheetXml,
};
use crate::worksheet_capture::capture_into;

/// Which reader parses `sheetData`; `Auto` chooses, `Serde` forces the
/// serde path (verification).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum ReaderMode {
    /// The direct reader where it applies.
    #[default]
    Auto,
    /// quick-xml's serde deserializer for `sheetData`.
    Serde,
}

/// Options of [`read_worksheet`].
#[derive(Debug, Clone, Copy, Default)]
pub struct WorksheetReadOptions {
    /// Keep only the first `row_limit` `row` elements found inside
    /// `sheetData` (at any depth); later rows are skipped unread.
    pub row_limit: Option<u32>,
    /// Most events serde may set aside per scope while a list is open;
    /// `None` means no bound.
    pub event_buffer_limit: Option<NonZeroUsize>,
    /// Reader choice for `sheetData`.
    pub mode: ReaderMode,
}

/// Failure of [`read_worksheet`].
#[derive(Debug)]
pub enum WorksheetReadError {
    /// The document is not well-formed XML.
    Syntax(quick_xml::Error),
    /// The document does not deserialize as a worksheet.
    Value(DeError),
    /// The input ended inside a row skipped by the row limit.
    TruncatedSkippedRow,
    /// The spool file failed.
    Io(io::Error),
}

impl std::fmt::Display for WorksheetReadError {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::Syntax(error) => error.fmt(formatter),
            Self::Value(error) => error.fmt(formatter),
            Self::TruncatedSkippedRow => {
                formatter.write_str("unexpected EOF while skipping worksheet row")
            }
            Self::Io(error) => error.fmt(formatter),
        }
    }
}

impl std::error::Error for WorksheetReadError {}

type Fail = WorksheetReadError;

/// Read a worksheet from `source`.
///
/// Returns the worksheet quick-xml's serde deserializer would produce for
/// the same input, or its error. `spool` is called only when `sheetData`
/// is read through serde (see `choose_sheet_data_mode`) and receives the
/// `sheetData` subtree.
pub fn read_worksheet<R: BufRead, S: Read + Write + Seek>(
    source: R,
    options: &WorksheetReadOptions,
    spool: impl FnOnce() -> io::Result<S>,
) -> Result<WorksheetXml, WorksheetReadError> {
    let mut input = Input {
        reader: Reader::from_reader(source),
        buf: Vec::with_capacity(4096),
        row_limit: options.row_limit,
        in_sheet_data: false,
        rows_kept: 0,
        skipping: None,
    };
    let mut machine = Machine::new(*options, spool);
    let worksheet = loop {
        let event = match input.next() {
            Ok(Some(event)) => event,
            Ok(None) => continue,
            Err(Fail::Syntax(error)) => return Err(machine.read_error(error)),
            Err(error) => return Err(error),
        };
        if machine.handle(event)? {
            if let Some(worksheet) = machine.finished.take() {
                break worksheet;
            }
        }
    };
    if options.row_limit.is_some() {
        // With a row limit the whole input is scanned, as the row filter
        // always did; malformed content after the root is an error.
        loop {
            match input.next()? {
                Some(Event::Eof) => break,
                _ => continue,
            }
        }
    }
    Ok(worksheet)
}

/// Where `sheetData` is parsed.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum SheetDataMode {
    Direct,
    Serde,
}

/// Choose the reader for `sheetData` when its start tag is reached.
///
/// The direct reader implements XML 1.0 text and attribute normalization
/// and follows the schema order that Excel writes, where
/// `conditionalFormatting` comes after `sheetData`. XML 1.1 documents (which
/// normalize line ends differently) and worksheets that place
/// `conditionalFormatting` before `sheetData` are read by quick-xml's serde
/// deserializer instead, with `sheetData` and the rest of the worksheet
/// parsed as separate documents. Both ways return the same values and errors
/// and apply the same skipped-event budget; only speed differs.
fn choose_sheet_data_mode(
    xml11: bool,
    conditional_formatting_seen: bool,
    forced: ReaderMode,
) -> SheetDataMode {
    if xml11 || conditional_formatting_seen || forced == ReaderMode::Serde {
        SheetDataMode::Serde
    } else {
        SheetDataMode::Direct
    }
}

/// The event source with the row filter applied first.
struct Input<R> {
    reader: Reader<R>,
    buf: Vec<u8>,
    row_limit: Option<u32>,
    in_sheet_data: bool,
    rows_kept: u32,
    skipping: Option<usize>,
}

impl<R: BufRead> Input<R> {
    /// The next event, or `None` for an event the row filter drops.
    fn next(&mut self) -> Result<Option<Event<'_>>, Fail> {
        self.buf.clear();
        let event = self
            .reader
            .read_event_into(&mut self.buf)
            .map_err(Fail::Syntax)?;
        let Some(limit) = self.row_limit else {
            return Ok(Some(event));
        };
        if let Some(depth) = &mut self.skipping {
            match &event {
                Event::Start(_) => *depth += 1,
                Event::End(_) => {
                    *depth -= 1;
                    if *depth == 0 {
                        self.skipping = None;
                    }
                }
                Event::Eof => return Err(Fail::TruncatedSkippedRow),
                _ => {}
            }
            return Ok(None);
        }
        match &event {
            Event::Start(element) if element.local_name().as_ref() == "sheetData" => {
                self.in_sheet_data = true;
            }
            Event::End(element) if element.local_name().as_ref() == "sheetData" => {
                self.in_sheet_data = false;
            }
            Event::Start(element)
                if self.in_sheet_data && element.local_name().as_ref() == "row" =>
            {
                if self.rows_kept >= limit {
                    self.skipping = Some(1);
                    return Ok(None);
                }
                self.rows_kept += 1;
            }
            Event::Empty(element)
                if self.in_sheet_data && element.local_name().as_ref() == "row" =>
            {
                if self.rows_kept >= limit {
                    return Ok(None);
                }
                self.rows_kept += 1;
            }
            _ => {}
        }
        Ok(Some(event))
    }
}

/// The element holding the list a set-aside or ignored subtree belongs to.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Holder {
    SheetData,
    Row,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum State {
    /// Before `sheetData` (direct mode) or outside it (serde mode).
    Skeleton,
    /// Directly inside `sheetData`.
    SheetData,
    /// Directly inside a row.
    Row,
    /// Inside a cell read by the fast path.
    Cell,
    /// Inside a cell left to serde; events are only copied.
    CellCopy,
    /// Inside an element serde ignores; `leading` until its first event.
    Ignore {
        holder: Holder,
        leading: bool,
        depth: usize,
    },
    /// Inside an element serde sets aside.
    SetAside {
        holder: Holder,
        depth: usize,
        run: bool,
        capture: Option<RowField>,
    },
    /// Inside a row element named like a row attribute, read before the
    /// cell list opened.
    Field { depth: usize, field: RowField },
    /// Inside `sheetData` read by serde; events go to the spool.
    SerdeSheetData { depth: usize },
    /// After `sheetData` (direct mode).
    Tail,
}

/// Row attribute fields that an element of the same name also sets.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum RowField {
    R,
    S,
    CustomFormat,
    Ht,
    Hidden,
    CustomHeight,
    OutlineLevel,
    Collapsed,
    ThickTop,
    ThickBot,
    Ph,
}

impl RowField {
    fn from_element(local: &str) -> Option<Self> {
        Some(match local {
            "@r" => Self::R,
            "@s" => Self::S,
            "@customFormat" => Self::CustomFormat,
            "@ht" => Self::Ht,
            "@hidden" => Self::Hidden,
            "@customHeight" => Self::CustomHeight,
            "@outlineLevel" => Self::OutlineLevel,
            "@collapsed" => Self::Collapsed,
            "@thickTop" => Self::ThickTop,
            "@thickBot" => Self::ThickBot,
            "@ph" => Self::Ph,
            _ => return None,
        })
    }

    const fn key(self) -> &'static str {
        match self {
            Self::R => "@r",
            Self::S => "@s",
            Self::CustomFormat => "@customFormat",
            Self::Ht => "@ht",
            Self::Hidden => "@hidden",
            Self::CustomHeight => "@customHeight",
            Self::OutlineLevel => "@outlineLevel",
            Self::Collapsed => "@collapsed",
            Self::ThickTop => "@thickTop",
            Self::ThickBot => "@thickBot",
            Self::Ph => "@ph",
        }
    }
}

/// Row attributes; the outer `Option` records presence for duplicates.
#[derive(Default)]
struct RowAttributes {
    r: Option<u32>,
    s: Option<Option<u32>>,
    custom_format: Option<Option<bool>>,
    ht: Option<Option<f64>>,
    hidden: Option<Option<bool>>,
    custom_height: Option<Option<bool>>,
    outline_level: Option<Option<u8>>,
    collapsed: Option<Option<bool>>,
    thick_top: Option<Option<bool>>,
    thick_bot: Option<Option<bool>>,
    ph: Option<Option<bool>>,
}

impl RowAttributes {
    fn is_set(&self, field: RowField) -> bool {
        match field {
            RowField::R => self.r.is_some(),
            RowField::S => self.s.is_some(),
            RowField::CustomFormat => self.custom_format.is_some(),
            RowField::Ht => self.ht.is_some(),
            RowField::Hidden => self.hidden.is_some(),
            RowField::CustomHeight => self.custom_height.is_some(),
            RowField::OutlineLevel => self.outline_level.is_some(),
            RowField::Collapsed => self.collapsed.is_some(),
            RowField::ThickTop => self.thick_top.is_some(),
            RowField::ThickBot => self.thick_bot.is_some(),
            RowField::Ph => self.ph.is_some(),
        }
    }
}

/// Set-aside row content that serde reads back when the row ends.
enum Replay {
    DuplicateCell,
    Field(RowField, Vec<u8>),
}

#[derive(Default)]
struct RowBuild {
    attributes: RowAttributes,
    cells: Vec<Cell>,
    /// Full name of the row's first cell; the cell list is open once set.
    cell_list: Option<String>,
    replay: Vec<Replay>,
    name: String,
    /// The start tag, `<` and `>` included.
    tag: Vec<u8>,
    name_len: usize,
    attributes_pending: bool,
    /// The `extLst` of the row as text, and how many of its elements are open.
    extension: Vec<u8>,
    extension_depth: usize,
    /// The text of the cells with content that only [`capture_into`] keeps, and
    /// their positions in `cells`.
    extra_text: Vec<u8>,
    extra_cells: Vec<usize>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum CellPart {
    Top,
    V,
    F,
    Is,
    IsT,
    Ignored(usize),
}

/// Cell attributes; the outer `Option` records presence for duplicates.
#[derive(Default)]
struct CellAttributes {
    r: Option<CompactCellRef>,
    s: Option<Option<u32>>,
    t: Option<CellTypeTag>,
    cm: Option<Option<u32>>,
    vm: Option<Option<u32>>,
    ph: Option<Option<bool>>,
}

/// The formula built from its attributes and a bit per attribute key of
/// [`FORMULA_ATTRIBUTES`] that was present, for duplicates.
#[derive(Default)]
struct FormulaAttributes {
    formula: CellFormula,
    seen: u16,
}

const FORMULA_ATTRIBUTES: [&str; 12] = [
    "t", "ref", "si", "aca", "dt2D", "dtr", "del1", "del2", "r1", "r2", "ca", "bx",
];

struct CellBuild {
    attributes: CellAttributes,
    f: Option<CellFormula>,
    v: Option<String>,
    is: Option<InlineString>,
    is_t: Option<String>,
    is_t_seen: bool,
    part: CellPart,
    /// Open elements of the cell, the cell included.
    level: usize,
    /// Namespace scopes the fast path opened inside the cell.
    scopes: usize,
    text: String,
    version: XmlVersion,
    /// Whether an element that only [`capture_into`] keeps was seen.
    has_extra: bool,
}

impl Default for CellBuild {
    fn default() -> Self {
        Self {
            attributes: CellAttributes::default(),
            f: None,
            v: None,
            is: None,
            is_t: None,
            is_t_seen: false,
            part: CellPart::Top,
            level: 0,
            scopes: 0,
            text: String::new(),
            version: XmlVersion::Implicit1_0,
            has_extra: false,
        }
    }
}

/// How the copied events of a fragment end.
enum FragmentEnd {
    Complete,
    Eof,
    Syntax(quick_xml::Error),
}

#[derive(Deserialize)]
struct CellList {
    #[serde(rename = "c", default)]
    cells: Vec<Cell>,
}

#[derive(Deserialize)]
struct SheetDataDocument {
    #[serde(rename = "sheetData")]
    sheet_data: SheetData,
}

#[derive(Deserialize)]
struct ProbeR {
    #[serde(rename = "@r")]
    value: u32,
}

#[derive(Deserialize)]
struct ProbeS {
    #[serde(rename = "@s")]
    value: Option<u32>,
}

#[derive(Deserialize)]
struct ProbeCustomFormat {
    #[serde(
        rename = "@customFormat",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    value: Option<bool>,
}

#[derive(Deserialize)]
struct ProbeHt {
    #[serde(rename = "@ht")]
    value: Option<f64>,
}

#[derive(Deserialize)]
struct ProbeHidden {
    #[serde(
        rename = "@hidden",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    value: Option<bool>,
}

#[derive(Deserialize)]
struct ProbeCustomHeight {
    #[serde(
        rename = "@customHeight",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    value: Option<bool>,
}

#[derive(Deserialize)]
struct ProbeOutlineLevel {
    #[serde(rename = "@outlineLevel")]
    value: Option<u8>,
}

/// Probe documents for the row attributes that read leniently.
macro_rules! lenient_bool_probes {
    ($($probe:ident = $key:literal),* $(,)?) => {$(
        #[derive(Deserialize)]
        struct $probe {
            #[serde(
                rename = $key,
                default,
                deserialize_with = "crate::styles::lenient_bool"
            )]
            value: Option<bool>,
        }
    )*};
}

lenient_bool_probes! {
    ProbeCollapsed = "@collapsed",
    ProbeThickTop = "@thickTop",
    ProbeThickBot = "@thickBot",
    ProbePh = "@ph",
}

fn parse_with<B: BufRead, T: DeserializeOwned>(
    reader: B,
    limit: Option<NonZeroUsize>,
    scope: Option<&NamespaceResolver>,
) -> Result<T, DeError> {
    let mut deserializer = Deserializer::from_reader(reader);
    deserializer.event_buffer_size(limit);
    if let Some(scope) = scope {
        *deserializer.resolver_mut() = scope.clone();
    }
    T::deserialize(&mut deserializer)
}

fn write_event<W: Write>(out: W, event: &Event<'_>) -> Result<(), Fail> {
    Writer::new(out)
        .write_event(event.borrow())
        .map_err(Fail::Io)
}

/// [`write_event`] into a buffer, copying the common events directly.
fn copy_event(out: &mut Vec<u8>, event: &Event<'_>) -> Result<(), Fail> {
    match event {
        Event::Start(start) => {
            out.push(b'<');
            out.extend_from_slice(start.as_bytes());
            out.push(b'>');
        }
        Event::Empty(start) => {
            out.push(b'<');
            out.extend_from_slice(start.as_bytes());
            out.extend_from_slice(b"/>");
        }
        Event::End(end) => {
            out.extend_from_slice(b"</");
            out.extend_from_slice(end.name().as_ref().as_bytes());
            out.push(b'>');
        }
        Event::Text(text) => out.extend_from_slice(text.as_bytes()),
        _ => write_event(out, event)?,
    }
    Ok(())
}

fn missed_end(name: &str) -> DeError {
    DeError::InvalidXml(quick_xml::Error::IllFormed(IllFormedError::MissingEndTag(
        name.to_string(),
    )))
}

fn may_bind(start: &BytesStart<'_>) -> bool {
    contains(start.attributes_raw().as_bytes(), b"xmlns")
}

/// Whether [`capture_into`] keeps an element of a row or cell with this name.
fn is_captured(local: &str) -> bool {
    matches!(local, "extLst" | "phoneticPr")
}

fn may_nil(start: &BytesStart<'_>) -> bool {
    contains(start.attributes_raw().as_bytes(), b"nil")
}

/// `(may_bind, may_nil)` of a start tag in one pass.
fn hints(start: &BytesStart<'_>) -> (bool, bool) {
    attribute_hints(start.attributes_raw().as_bytes())
}

const XML11_DECL: &[u8] = br#"<?xml version="1.1"?>"#;
const XML10_DECL: &[u8] = br#"<?xml version="1.0"?>"#;

/// Whether text is blank under XML 1.0 and under XML 1.1 normalization.
fn blank_under_versions(bytes: &[u8]) -> (bool, bool) {
    let blank10 = bytes.iter().copied().all(is_xml_space);
    if blank10 || !version_sensitive(bytes) {
        return (blank10, blank10);
    }
    let blank11 = std::str::from_utf8(bytes).is_ok_and(|text| {
        text.chars()
            .all(|ch| matches!(ch, ' ' | '\t' | '\r' | '\n' | '\u{85}' | '\u{2028}'))
    });
    (blank10, blank11)
}

/// The element field names of [`WorksheetXml`], taken from its own
/// `Deserialize` implementation.
fn worksheet_field_names() -> &'static [&'static str] {
    static NAMES: OnceLock<Vec<&'static str>> = OnceLock::new();
    NAMES.get_or_init(|| {
        let fields = match WorksheetXml::deserialize(FieldCapture) {
            Err(Captured(Some(fields))) => fields,
            _ => &[],
        };
        fields
            .iter()
            .copied()
            .filter(|name| !name.starts_with('@') && !name.starts_with('$'))
            .collect()
    })
}

fn worksheet_field(local: &str) -> Option<&'static str> {
    worksheet_field_names()
        .iter()
        .copied()
        .find(|name| *name == local)
}

/// A deserializer that only records the field list of a struct.
struct FieldCapture;

#[derive(Debug)]
struct Captured(Option<&'static [&'static str]>);

impl std::fmt::Display for Captured {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str("field capture")
    }
}

impl std::error::Error for Captured {}

impl serde::de::Error for Captured {
    fn custom<T: std::fmt::Display>(_message: T) -> Self {
        Self(None)
    }
}

impl<'de> serde::Deserializer<'de> for FieldCapture {
    type Error = Captured;

    fn deserialize_any<V: serde::de::Visitor<'de>>(
        self,
        _visitor: V,
    ) -> Result<V::Value, Captured> {
        Err(Captured(None))
    }

    fn deserialize_struct<V: serde::de::Visitor<'de>>(
        self,
        _name: &'static str,
        fields: &'static [&'static str],
        _visitor: V,
    ) -> Result<V::Value, Captured> {
        Err(Captured(Some(fields)))
    }

    serde::forward_to_deserialize_any! {
        bool i8 i16 i32 i64 i128 u8 u16 u32 u64 u128 f32 f64 char str string
        bytes byte_buf option unit unit_struct newtype_struct seq tuple
        tuple_struct map enum identifier ignored_any
    }
}

/// Put the fields of `tail` into `head`; a typed field is in at most one of
/// them, and captured children keep their document order.
fn merge(head: &mut WorksheetXml, tail: WorksheetXml) {
    let WorksheetXml {
        xmlns: _,
        xmlns_r: _,
        sheet_pr,
        dimension,
        sheet_views,
        sheet_format_pr,
        cols,
        sheet_data: _,
        sheet_protection,
        auto_filter,
        merge_cells,
        conditional_formatting,
        data_validations,
        hyperlinks,
        print_options,
        page_margins,
        page_setup,
        header_footer,
        row_breaks,
        col_breaks,
        drawing,
        legacy_drawing,
        controls,
        table_parts,
        opaque,
        nested,
        row_extensions,
        ext_lst,
    } = tail;
    fn take<T>(target: &mut Option<T>, value: Option<T>) {
        if target.is_none() {
            *target = value;
        }
    }
    take(&mut head.sheet_pr, sheet_pr);
    take(&mut head.dimension, dimension);
    take(&mut head.sheet_views, sheet_views);
    take(&mut head.sheet_format_pr, sheet_format_pr);
    take(&mut head.cols, cols);
    take(&mut head.sheet_protection, sheet_protection);
    take(&mut head.auto_filter, auto_filter);
    take(&mut head.merge_cells, merge_cells);
    if head.conditional_formatting.is_empty() {
        head.conditional_formatting = conditional_formatting;
    }
    take(&mut head.data_validations, data_validations);
    take(&mut head.hyperlinks, hyperlinks);
    take(&mut head.print_options, print_options);
    take(&mut head.page_margins, page_margins);
    take(&mut head.page_setup, page_setup);
    take(&mut head.header_footer, header_footer);
    take(&mut head.row_breaks, row_breaks);
    take(&mut head.col_breaks, col_breaks);
    take(&mut head.drawing, drawing);
    take(&mut head.legacy_drawing, legacy_drawing);
    take(&mut head.controls, controls);
    take(&mut head.table_parts, table_parts);
    head.opaque.extend(opaque);
    head.nested.extend(nested);
    // Only the part with `sheetData` has any, so the references stay valid.
    head.row_extensions.extend(row_extensions);
    head.ext_lst.extend(ext_lst);
}

struct SerdeSpool<S: Read + Write + Seek> {
    writer: BufWriter<S>,
    version_at_start: XmlVersion,
}

struct Machine<S: Read + Write + Seek, F: FnOnce() -> io::Result<S>> {
    options: WorksheetReadOptions,
    spool_factory: Option<F>,
    spool: Option<SerdeSpool<S>>,
    version: XmlVersion,
    ns: Ns,
    skip: SkipBuffer,
    state: State,
    /// Open elements outside `sheetData`.
    level: usize,
    skeleton: Vec<u8>,
    root_tag: Vec<u8>,
    root_name: String,
    head_fields: Vec<&'static str>,
    conditional_formatting_seen: bool,
    sheet_data_done: bool,
    head: Option<WorksheetXml>,
    /// The document `head` was parsed from.
    head_document: Vec<u8>,
    sheet_scope: Option<NamespaceResolver>,
    sheet_data_name: String,
    /// The start tag of `sheetData`, `<` and `>` included (direct mode).
    sheet_data_tag: Vec<u8>,
    /// The document `rows` was parsed from, kept only when [`capture_into`] has
    /// content to take from it (serde mode).
    sheet_data_document: Option<Vec<u8>>,
    rows: Vec<Row>,
    /// The text of the rows and cells with content that only [`capture_into`]
    /// keeps, without the others, and their positions (direct mode).
    extra_rows: Vec<u8>,
    extra_positions: Vec<(usize, Vec<usize>)>,
    row_list: Option<String>,
    duplicate_row: bool,
    /// Blank-so-far flag of the text run at list level, if one is open.
    run: Option<bool>,
    /// A run part whose blankness depends on the version in force at the
    /// next interesting event: (XML 1.0, XML 1.1).
    deferred_part: Option<(bool, bool)>,
    row: RowBuild,
    cell: CellBuild,
    scratch: Vec<u8>,
    fragment: Vec<u8>,
    field_bytes: Vec<u8>,
    subtree_name: String,
    reference: String,
    tail: Vec<u8>,
    tail_cut: Option<(usize, &'static str)>,
    finished: Option<WorksheetXml>,
}

impl<S: Read + Write + Seek, F: FnOnce() -> io::Result<S>> Machine<S, F> {
    fn new(options: WorksheetReadOptions, spool_factory: F) -> Self {
        Self {
            options,
            spool_factory: Some(spool_factory),
            spool: None,
            version: XmlVersion::Implicit1_0,
            ns: Ns::new(),
            skip: SkipBuffer::new(options.event_buffer_limit),
            state: State::Skeleton,
            level: 0,
            skeleton: Vec::new(),
            root_tag: Vec::new(),
            root_name: String::new(),
            head_fields: Vec::new(),
            conditional_formatting_seen: false,
            sheet_data_done: false,
            head: None,
            head_document: Vec::new(),
            sheet_scope: None,
            sheet_data_name: String::new(),
            sheet_data_tag: Vec::new(),
            sheet_data_document: None,
            rows: Vec::new(),
            extra_rows: Vec::new(),
            extra_positions: Vec::new(),
            row_list: None,
            duplicate_row: false,
            run: None,
            deferred_part: None,
            row: RowBuild::default(),
            cell: CellBuild::default(),
            scratch: Vec::new(),
            fragment: Vec::new(),
            field_bytes: Vec::new(),
            subtree_name: String::new(),
            reference: String::new(),
            tail: Vec::new(),
            tail_cut: None,
            finished: None,
        }
    }

    fn limit(&self) -> Option<NonZeroUsize> {
        self.options.event_buffer_limit
    }

    /// Process one event; `true` once the worksheet is complete (it is
    /// then in `self.finished`).
    fn handle(&mut self, event: Event<'_>) -> Result<bool, Fail> {
        let finished = match self.state {
            State::Skeleton => self.skeleton_event(event)?,
            State::Tail => self.tail_event(event)?,
            State::SerdeSheetData { .. } => {
                self.serde_sheet_data_event(event)?;
                return Ok(false);
            }
            State::Cell => {
                self.cell_event(event)?;
                return Ok(false);
            }
            State::CellCopy => {
                self.cell_copy_event(event)?;
                return Ok(false);
            }
            State::Field { .. } => {
                self.field_event(event)?;
                return Ok(false);
            }
            _ => {
                self.list_scope_event(event)?;
                return Ok(false);
            }
        };
        let done = finished.is_some();
        self.finished = finished;
        Ok(done)
    }

    /// The error for a read failure, after what serde completes before it.
    fn read_error(&mut self, error: quick_xml::Error) -> Fail {
        match self.state {
            State::Cell | State::CellCopy => match self.run_fragment(FragmentEnd::Syntax(error)) {
                Err(fail) => fail,
                Ok(()) => Fail::Value(missed_end(&self.row.name)),
            },
            State::Field { field, .. } => {
                match self.probe_field(field, FragmentEnd::Syntax(error)) {
                    Err(fail) => fail,
                    Ok(()) => Fail::Value(missed_end(&self.row.name)),
                }
            }
            State::SheetData | State::Row => match self.finish_pending() {
                Err(fail) => fail,
                Ok(()) => Fail::Syntax(error),
            },
            State::SetAside { holder, run, .. } => {
                if run {
                    if let Err(fail) = self.push(holder) {
                        return fail;
                    }
                }
                Fail::Syntax(error)
            }
            _ => Fail::Syntax(error),
        }
    }

    // ---- outside sheetData -------------------------------------------------

    fn skeleton_event(&mut self, event: Event<'_>) -> Result<Option<WorksheetXml>, Fail> {
        if let Event::Decl(decl) = &event {
            if let Ok(version) = declared_version(decl) {
                self.version = version;
            }
        }
        match &event {
            Event::Start(start) | Event::Empty(start) => {
                let empty = matches!(event, Event::Empty(_));
                if self.level == 0 {
                    self.root_tag.clear();
                    self.root_tag.push(b'<');
                    self.root_tag.extend_from_slice(start.as_bytes());
                    self.root_tag.push(b'>');
                    self.root_name.clear();
                    self.root_name.push_str(start.name().as_ref());
                    self.ns.push(start, may_bind(start)).map_err(Fail::Value)?;
                } else if self.level == 1 && !self.sheet_data_done {
                    let local = local_name(start.name().into_inner());
                    if local == "sheetData" {
                        return self.begin_sheet_data(start, empty).map(|()| None);
                    }
                    if local == "conditionalFormatting" {
                        self.conditional_formatting_seen = true;
                    }
                    if let Some(field) = worksheet_field(local) {
                        self.head_fields.push(field);
                    }
                }
                write_event(&mut self.skeleton, &event)?;
                if empty {
                    if self.level == 0 {
                        return self.finish_skeleton().map(Some);
                    }
                } else {
                    self.level += 1;
                }
            }
            Event::End(_) => {
                write_event(&mut self.skeleton, &event)?;
                self.level = self.level.saturating_sub(1);
                if self.level == 0 {
                    return self.finish_skeleton().map(Some);
                }
            }
            Event::Eof => return self.finish_skeleton().map(Some),
            _ => write_event(&mut self.skeleton, &event)?,
        }
        Ok(None)
    }

    /// Parse the skeleton as the whole worksheet; rows come from the serde
    /// path's `sheetData` document, if one was read.
    fn finish_skeleton(&mut self) -> Result<WorksheetXml, Fail> {
        let mut worksheet: WorksheetXml =
            parse_with(&self.skeleton[..], self.limit(), None).map_err(Fail::Value)?;
        capture_into(&mut worksheet, &self.skeleton).map_err(Fail::Value)?;
        let rows = std::mem::take(&mut self.rows);
        (worksheet.sheet_data.rows, worksheet.row_extensions) =
            match self.sheet_data_document.take() {
                Some(document) => {
                    capture_rows(rows, &worksheet.xmlns, &document).map_err(Fail::Value)?
                }
                None => (rows, Vec::new()),
            };
        Ok(worksheet)
    }

    /// Add to the rows and cells listed in `extra_positions` the content that
    /// serde ignores in them, and return the extensions of the rows. All are read
    /// from one document, so that the cost of the root element does not grow with
    /// their number.
    fn capture_extra_rows(&mut self, namespace: &str) -> Result<Vec<XmlFragment>, DeError> {
        let positions = std::mem::take(&mut self.extra_positions);
        if positions.is_empty() {
            return Ok(Vec::new());
        }
        let mut document = self.root_tag.clone();
        document.extend_from_slice(&self.sheet_data_tag);
        document.append(&mut self.extra_rows);
        for name in [&self.sheet_data_name, &self.root_name] {
            document.extend_from_slice(b"</");
            document.extend_from_slice(name.as_bytes());
            document.push(b'>');
        }
        // The document holds only the listed rows and cells: move those out,
        // and back in after the capture.
        let mut picked = Vec::with_capacity(positions.len());
        for (row, cells) in &positions {
            let row = &mut self.rows[*row];
            let cells = cells
                .iter()
                .map(|cell| std::mem::take(&mut row.cells[*cell]));
            picked.push(Row {
                cells: cells.collect(),
                ..Default::default()
            });
        }
        let (picked, extensions) = capture_rows(picked, namespace, &document)?;
        for ((row, cells), picked) in positions.into_iter().zip(picked) {
            let row = &mut self.rows[row];
            row.ext_lst = picked.ext_lst;
            for (cell, picked) in cells.into_iter().zip(picked.cells) {
                row.cells[cell] = picked;
            }
        }
        Ok(extensions)
    }

    fn begin_sheet_data(&mut self, start: &BytesStart<'_>, empty: bool) -> Result<(), Fail> {
        self.sheet_data_name.clear();
        self.sheet_data_name.push_str(start.name().as_ref());
        let mode = choose_sheet_data_mode(
            self.version == XmlVersion::Explicit1_1,
            self.conditional_formatting_seen,
            self.options.mode,
        );
        if mode == SheetDataMode::Serde {
            return self.begin_serde_sheet_data(start, empty);
        }
        // Head document: everything before sheetData, an empty sheetData
        // with the same attributes, and the root end tag.
        let mut head = std::mem::take(&mut self.skeleton);
        write_event(&mut head, &Event::Empty(start.borrow()))?;
        head.extend_from_slice(b"</");
        head.extend_from_slice(self.root_name.as_bytes());
        head.push(b'>');
        let worksheet: WorksheetXml =
            parse_with(&head[..], self.limit(), None).map_err(Fail::Value)?;
        self.head = Some(worksheet);
        self.head_document = head;
        self.head_fields.push("sheetData");
        self.sheet_data_tag.push(b'<');
        self.sheet_data_tag.extend_from_slice(start.as_bytes());
        self.sheet_data_tag.push(b'>');
        self.ns.push(start, may_bind(start)).map_err(Fail::Value)?;
        self.sheet_scope = Some(self.ns.snapshot());
        if empty {
            self.ns.pop();
            self.begin_tail()
        } else {
            self.state = State::SheetData;
            Ok(())
        }
    }

    fn begin_serde_sheet_data(&mut self, start: &BytesStart<'_>, empty: bool) -> Result<(), Fail> {
        let factory = self
            .spool_factory
            .take()
            .ok_or_else(|| Fail::Io(io::Error::other("spool already used")))?;
        let mut writer = BufWriter::new(factory().map_err(Fail::Io)?);
        if self.version == XmlVersion::Explicit1_1 {
            writer.write_all(XML11_DECL).map_err(Fail::Io)?;
        }
        writer.write_all(&self.root_tag).map_err(Fail::Io)?;
        let event = if empty {
            Event::Empty(start.borrow())
        } else {
            Event::Start(start.borrow())
        };
        write_event(&mut writer, &event)?;
        write_event(&mut self.skeleton, &Event::Empty(start.borrow()))?;
        self.spool = Some(SerdeSpool {
            writer,
            version_at_start: self.version,
        });
        if empty {
            self.finish_serde_sheet_data(true)
        } else {
            self.state = State::SerdeSheetData { depth: 0 };
            Ok(())
        }
    }

    fn serde_sheet_data_event(&mut self, event: Event<'_>) -> Result<(), Fail> {
        let State::SerdeSheetData { depth } = &mut self.state else {
            return Ok(());
        };
        if let Event::Decl(decl) = &event {
            if let Ok(version) = declared_version(decl) {
                self.version = version;
            }
        }
        let mut done = false;
        match &event {
            Event::Start(start) => {
                *depth += 1;
                self.cell.has_extra |= is_captured(local_name(start.name().into_inner()));
            }
            Event::Empty(start) => {
                self.cell.has_extra |= is_captured(local_name(start.name().into_inner()));
            }
            Event::End(_) => {
                if *depth == 0 {
                    done = true;
                } else {
                    *depth -= 1;
                }
            }
            Event::Eof => return self.finish_serde_sheet_data(false),
            _ => {}
        }
        if let Some(spool) = &mut self.spool {
            write_event(&mut spool.writer, &event)?;
        }
        if done {
            self.finish_serde_sheet_data(true)?;
        }
        Ok(())
    }

    fn finish_serde_sheet_data(&mut self, complete: bool) -> Result<(), Fail> {
        let Some(SerdeSpool {
            mut writer,
            version_at_start,
        }) = self.spool.take()
        else {
            return Ok(());
        };
        if complete {
            writer.write_all(b"</").map_err(Fail::Io)?;
            writer
                .write_all(self.root_name.as_bytes())
                .map_err(Fail::Io)?;
            writer.write_all(b">").map_err(Fail::Io)?;
        }
        let mut spool = writer
            .into_inner()
            .map_err(|error| Fail::Io(error.into_error()))?;
        spool.flush().map_err(Fail::Io)?;
        spool.seek(SeekFrom::Start(0)).map_err(Fail::Io)?;
        let document: SheetDataDocument =
            parse_with(BufReader::new(&mut spool), self.limit(), None).map_err(Fail::Value)?;
        self.rows = document.sheet_data.rows;
        if self.cell.has_extra {
            let mut text = Vec::new();
            spool.seek(SeekFrom::Start(0)).map_err(Fail::Io)?;
            spool.read_to_end(&mut text).map_err(Fail::Io)?;
            self.sheet_data_document = Some(text);
        }
        if self.version != version_at_start {
            let decl = if self.version == XmlVersion::Explicit1_1 {
                XML11_DECL
            } else {
                XML10_DECL
            };
            self.skeleton.extend_from_slice(decl);
        }
        self.sheet_data_done = true;
        self.state = State::Skeleton;
        Ok(())
    }

    fn begin_tail(&mut self) -> Result<(), Fail> {
        self.tail.clear();
        if self.version == XmlVersion::Explicit1_1 {
            self.tail.extend_from_slice(XML11_DECL);
        }
        self.tail.extend_from_slice(&self.root_tag);
        self.tail.extend_from_slice(b"<sheetData/>");
        self.level = 1;
        self.state = State::Tail;
        Ok(())
    }

    fn tail_event(&mut self, event: Event<'_>) -> Result<Option<WorksheetXml>, Fail> {
        match &event {
            Event::Start(start) | Event::Empty(start) => {
                if self.level == 1 && self.tail_cut.is_none() {
                    let local = local_name(start.name().into_inner());
                    if let Some(field) = worksheet_field(local) {
                        if self.head_fields.contains(&field) {
                            self.tail_cut = Some((self.tail.len(), field));
                        }
                    }
                }
                write_event(&mut self.tail, &event)?;
                if matches!(event, Event::Start(_)) {
                    self.level += 1;
                }
            }
            Event::End(_) => {
                write_event(&mut self.tail, &event)?;
                self.level = self.level.saturating_sub(1);
                if self.level == 0 {
                    return self.finish_direct(true).map(Some);
                }
            }
            Event::Eof => return self.finish_direct(false).map(Some),
            _ => write_event(&mut self.tail, &event)?,
        }
        Ok(None)
    }

    fn finish_direct(&mut self, complete: bool) -> Result<WorksheetXml, Fail> {
        let duplicate_field = self.tail_cut.map(|(at, field)| {
            self.tail.truncate(at);
            self.tail.extend_from_slice(b"</");
            self.tail.extend_from_slice(self.root_name.as_bytes());
            self.tail.push(b'>');
            field
        });
        let mut tail: WorksheetXml =
            parse_with(&self.tail[..], self.limit(), None).map_err(Fail::Value)?;
        if let Some(field) = duplicate_field {
            return Err(Fail::Value(duplicate(field)));
        }
        if !complete {
            return Err(Fail::Value(missed_end(&self.root_name)));
        }
        let mut worksheet = self
            .head
            .take()
            .ok_or_else(|| Fail::Value(missing("sheetData")))?;
        capture_into(&mut worksheet, &self.head_document).map_err(Fail::Value)?;
        worksheet.row_extensions = self
            .capture_extra_rows(&worksheet.xmlns)
            .map_err(Fail::Value)?;
        capture_into(&mut tail, &self.tail).map_err(Fail::Value)?;
        merge(&mut worksheet, tail);
        worksheet.sheet_data.rows = std::mem::take(&mut self.rows);
        Ok(worksheet)
    }

    // ---- sheetData and rows ------------------------------------------------

    fn holder_name(&self, holder: Holder) -> &str {
        match holder {
            Holder::SheetData => &self.sheet_data_name,
            Holder::Row => &self.row.name,
        }
    }

    fn list_open(&self, holder: Holder) -> bool {
        match holder {
            Holder::SheetData => self.row_list.is_some(),
            Holder::Row => self.row.cell_list.is_some(),
        }
    }

    fn push(&mut self, holder: Holder) -> Result<(), Fail> {
        match holder {
            Holder::SheetData => self.skip.push_outer(),
            Holder::Row => self.skip.push_inner(),
        }
        .map_err(Fail::Value)
    }

    fn current_holder(&self) -> Holder {
        if self.state == State::Row {
            Holder::Row
        } else {
            Holder::SheetData
        }
    }

    /// Settle what serde completes before the next event: deferred row
    /// attributes, a deferred run part and the open run.
    fn finish_pending(&mut self) -> Result<(), Fail> {
        self.resolve_deferred()?;
        self.end_run()
    }

    fn resolve_deferred(&mut self) -> Result<(), Fail> {
        if let Some((blank10, blank11)) = self.deferred_part.take() {
            let blank = if self.version == XmlVersion::Explicit1_1 {
                blank11
            } else {
                blank10
            };
            if let Some(run) = &mut self.run {
                *run &= blank;
            }
        }
        if self.row.attributes_pending {
            self.row.attributes_pending = false;
            let tag = std::mem::take(&mut self.row.tag);
            let result = std::str::from_utf8(&tag[1..tag.len() - 1])
                .map_err(|error| Fail::Value(DeError::Custom(error.to_string())))
                .and_then(|content| {
                    let start = BytesStart::from_content(content, self.row.name_len);
                    self.row_attributes(&start)
                });
            self.row.tag = tag;
            result?;
        }
        Ok(())
    }

    fn end_run(&mut self) -> Result<(), Fail> {
        if let Some(blank) = self.run.take() {
            let holder = self.current_holder();
            if !blank && self.list_open(holder) {
                self.push(holder)?;
            }
        }
        Ok(())
    }

    fn run_part(&mut self, bytes: &[u8]) {
        let (blank10, blank11) = blank_under_versions(bytes);
        let run = self.run.get_or_insert(true);
        if blank10 == blank11 {
            *run &= blank10;
        } else {
            self.deferred_part = Some((blank10, blank11));
        }
    }

    /// An event at list level (`sheetData` or a row) or inside a subtree
    /// set aside or ignored there.
    fn list_scope_event(&mut self, event: Event<'_>) -> Result<(), Fail> {
        if self.row.extension_depth > 0 {
            copy_event(&mut self.row.extension, &event)?;
            match &event {
                Event::Start(_) => self.row.extension_depth += 1,
                Event::End(_) => self.row.extension_depth -= 1,
                _ => {}
            }
        }
        match &event {
            Event::Decl(decl) => {
                if matches!(self.state, State::Ignore { leading: false, .. }) {
                    return Ok(());
                }
                return match declared_version(decl) {
                    Ok(version) => {
                        self.version = version;
                        Ok(())
                    }
                    Err(error) => {
                        match self.state {
                            State::SheetData | State::Row => self.finish_pending()?,
                            State::SetAside {
                                holder, run: true, ..
                            } => self.push(holder)?,
                            _ => {}
                        }
                        Err(Fail::Value(error))
                    }
                };
            }
            Event::Comment(_) | Event::PI(_) => return Ok(()),
            _ => {}
        }
        match self.state {
            State::SheetData | State::Row => {
                self.resolve_deferred()?;
                self.list_event(event)
            }
            State::Ignore { .. } => self.ignore_event(&event),
            State::SetAside { .. } => self.set_aside_event(&event),
            _ => Ok(()),
        }
    }

    fn list_event(&mut self, event: Event<'_>) -> Result<(), Fail> {
        match &event {
            Event::Text(text) => self.run_part(text.as_bytes()),
            Event::CData(cdata) => self.run_part(cdata.as_bytes()),
            Event::GeneralRef(reference) => {
                self.reference.clear();
                push_reference(&mut self.reference, reference).map_err(Fail::Value)?;
                let blank = self.reference.bytes().all(is_xml_space);
                let run = self.run.get_or_insert(true);
                *run &= blank;
            }
            Event::DocType(_) => {}
            Event::Start(start) | Event::Empty(start) => {
                self.end_run()?;
                let empty = matches!(event, Event::Empty(_));
                if self.state == State::Row {
                    self.row_child(start, empty)?;
                } else {
                    self.sheet_data_child(start, empty)?;
                }
            }
            Event::End(_) => {
                self.end_run()?;
                if self.state == State::Row {
                    self.finish_row()?;
                } else {
                    if self.duplicate_row {
                        return Err(Fail::Value(duplicate("row")));
                    }
                    self.ns.pop();
                    self.begin_tail()?;
                }
            }
            Event::Eof => {
                self.end_run()?;
                let holder = self.current_holder();
                return Err(Fail::Value(missed_end(self.holder_name(holder))));
            }
            _ => {}
        }
        Ok(())
    }

    fn sheet_data_child(&mut self, start: &BytesStart<'_>, empty: bool) -> Result<(), Fail> {
        let name = start.name();
        if local_name(name.as_ref()) == "row" {
            match &self.row_list {
                Some(first) if first.as_str() != name.as_ref() => {
                    self.duplicate_row = true;
                    return self.begin_set_aside(start, empty, Holder::SheetData, None);
                }
                Some(_) => {}
                None => self.row_list = Some(name.as_ref().to_string()),
            }
            return self.begin_row(start, empty);
        }
        if self.row_list.is_some() {
            self.begin_set_aside(start, empty, Holder::SheetData, None)
        } else {
            self.begin_ignore(start, empty, Holder::SheetData)
        }
    }

    fn row_child(&mut self, start: &BytesStart<'_>, empty: bool) -> Result<(), Fail> {
        let name = start.name();
        let local = local_name(name.as_ref());
        if local == "c" {
            match &self.row.cell_list {
                Some(first) if first.as_str() != name.as_ref() => {
                    self.row.replay.push(Replay::DuplicateCell);
                    return self.begin_set_aside(start, empty, Holder::Row, None);
                }
                Some(_) => {}
                None => self.row.cell_list = Some(name.as_ref().to_string()),
            }
            return self.begin_cell(start, empty);
        }
        if let Some(field) = RowField::from_element(local) {
            if self.row.cell_list.is_some() {
                return self.begin_set_aside(start, empty, Holder::Row, Some(field));
            }
            if self.row.attributes.is_set(field) {
                return Err(Fail::Value(duplicate(field.key())));
            }
            self.field_bytes.clear();
            let event = if empty {
                Event::Empty(start.borrow())
            } else {
                Event::Start(start.borrow())
            };
            write_event(&mut self.field_bytes, &event)?;
            if empty {
                return self.probe_field(field, FragmentEnd::Complete);
            }
            self.state = State::Field { depth: 0, field };
            return Ok(());
        }
        if local == "extLst" && self.row.extension.is_empty() {
            let event = if empty {
                Event::Empty(start.borrow())
            } else {
                Event::Start(start.borrow())
            };
            copy_event(&mut self.row.extension, &event)?;
            self.row.extension_depth = usize::from(!empty);
        }
        if self.row.cell_list.is_some() {
            self.begin_set_aside(start, empty, Holder::Row, None)
        } else {
            self.begin_ignore(start, empty, Holder::Row)
        }
    }

    fn begin_row(&mut self, start: &BytesStart<'_>, empty: bool) -> Result<(), Fail> {
        let row = &mut self.row;
        row.attributes = RowAttributes::default();
        row.cells = Vec::new();
        row.cell_list = None;
        row.replay.clear();
        row.name.clear();
        row.name.push_str(start.name().as_ref());
        row.name_len = row.name.len();
        row.tag.clear();
        row.tag.push(b'<');
        row.tag.extend_from_slice(start.as_bytes());
        row.tag.push(b'>');
        row.attributes_pending = false;
        row.extension.clear();
        row.extension_depth = 0;
        row.extra_text.clear();
        row.extra_cells.clear();
        self.ns.push(start, may_bind(start)).map_err(Fail::Value)?;
        if !empty && version_sensitive(start.as_bytes()) {
            // Serde normalizes these values in the version declared before
            // the row's first event.
            self.row.attributes_pending = true;
        } else {
            self.row_attributes(start)?;
        }
        if empty {
            self.finish_row()
        } else {
            self.state = State::Row;
            Ok(())
        }
    }

    fn row_attributes(&mut self, start: &BytesStart<'_>) -> Result<(), Fail> {
        let version = self.version;
        let mut attributes = std::mem::take(&mut self.row.attributes);
        let result = visit_attributes(start, &mut attributes, |row, attribute| {
            let key = attribute.key.as_ref();
            let field = match attribute_key(key) {
                "r" => RowField::R,
                "s" => RowField::S,
                "customFormat" => RowField::CustomFormat,
                "ht" => RowField::Ht,
                "hidden" => RowField::Hidden,
                "customHeight" => RowField::CustomHeight,
                "outlineLevel" => RowField::OutlineLevel,
                "collapsed" => RowField::Collapsed,
                "thickTop" => RowField::ThickTop,
                "thickBot" => RowField::ThickBot,
                "ph" => RowField::Ph,
                _ => return Ok(()),
            };
            if row.is_set(field) {
                return Err(duplicate(field.key()));
            }
            let value = attr_value(key, &attribute.value, version)?;
            match field {
                RowField::R => row.r = Some(explicit_row_number(parse_simple_str(&value)?)),
                RowField::S => row.s = Some(parse_simple_str(&value)?),
                RowField::CustomFormat => row.custom_format = Some(parse_bool_option(&value)?),
                RowField::Ht => row.ht = Some(parse_simple_str(&value)?),
                RowField::Hidden => row.hidden = Some(parse_bool_option(&value)?),
                RowField::CustomHeight => row.custom_height = Some(parse_bool_option(&value)?),
                RowField::OutlineLevel => row.outline_level = Some(parse_simple_str(&value)?),
                RowField::Collapsed => row.collapsed = Some(crate::boolean::parse(&value)),
                RowField::ThickTop => row.thick_top = Some(crate::boolean::parse(&value)),
                RowField::ThickBot => row.thick_bot = Some(crate::boolean::parse(&value)),
                RowField::Ph => row.ph = Some(crate::boolean::parse(&value)),
            }
            Ok(())
        });
        self.row.attributes = attributes;
        result.map_err(Fail::Value)
    }

    fn finish_row(&mut self) -> Result<(), Fail> {
        self.resolve_deferred()?;
        self.skip.release_inner();
        let replay = std::mem::take(&mut self.row.replay);
        for item in replay {
            match item {
                Replay::DuplicateCell => return Err(Fail::Value(duplicate("c"))),
                Replay::Field(field, bytes) => {
                    if self.row.attributes.is_set(field) {
                        return Err(Fail::Value(duplicate(field.key())));
                    }
                    self.field_bytes = bytes;
                    self.probe_field(field, FragmentEnd::Complete)?;
                }
            }
        }
        let attributes = std::mem::take(&mut self.row.attributes);
        // The buffer is reused, so that a stored row has no spare capacity: all
        // rows of a sheet are held before anything could shrink them.
        let mut cells = Vec::with_capacity(self.row.cells.len());
        cells.append(&mut self.row.cells);
        self.rows.push(Row {
            r: attributes.r.unwrap_or(Row::IMPLICIT),
            s: attributes.s.flatten(),
            custom_format: attributes.custom_format.flatten(),
            ht: attributes.ht.flatten(),
            hidden: attributes.hidden.flatten(),
            custom_height: attributes.custom_height.flatten(),
            outline_level: attributes.outline_level.flatten(),
            collapsed: attributes.collapsed.flatten(),
            thick_top: attributes.thick_top.flatten(),
            thick_bot: attributes.thick_bot.flatten(),
            ph: attributes.ph.flatten(),
            cells,
            ext_lst: Default::default(),
        });
        if !self.row.extension.is_empty() || !self.row.extra_cells.is_empty() {
            self.extra_rows.extend_from_slice(&self.row.tag);
            self.extra_rows.append(&mut self.row.extra_text);
            self.extra_rows.append(&mut self.row.extension);
            self.extra_rows.extend_from_slice(b"</");
            self.extra_rows.extend_from_slice(self.row.name.as_bytes());
            self.extra_rows.push(b'>');
            let cells = std::mem::take(&mut self.row.extra_cells);
            self.extra_positions.push((self.rows.len() - 1, cells));
        }
        self.ns.pop();
        self.state = State::SheetData;
        Ok(())
    }

    fn field_event(&mut self, event: Event<'_>) -> Result<(), Fail> {
        let State::Field { depth, field } = &mut self.state else {
            return Ok(());
        };
        let field = *field;
        if matches!(event, Event::Eof) {
            return self.probe_field(field, FragmentEnd::Eof);
        }
        write_event(&mut self.field_bytes, &event)?;
        match &event {
            Event::Start(_) => *depth += 1,
            Event::End(_) => {
                if *depth == 0 {
                    self.state = State::Row;
                    return self.probe_field(field, FragmentEnd::Complete);
                }
                *depth -= 1;
            }
            _ => {}
        }
        Ok(())
    }

    /// Parse a row element named like a row attribute with serde, inside
    /// the row's own start tag, and store the value it sets.
    fn probe_field(&mut self, field: RowField, end: FragmentEnd) -> Result<(), Fail> {
        self.fragment.clear();
        if self.version == XmlVersion::Explicit1_1 {
            self.fragment.extend_from_slice(XML11_DECL);
        }
        self.fragment.extend_from_slice(&self.row.tag);
        self.fragment.extend_from_slice(&self.field_bytes);
        if matches!(end, FragmentEnd::Complete) {
            self.fragment.extend_from_slice(b"</");
            self.fragment.extend_from_slice(self.row.name.as_bytes());
            self.fragment.push(b'>');
        }
        let limit = self.limit();
        let scope = self.sheet_scope.as_ref();
        let fragment = &self.fragment[..];
        let attributes = &mut self.row.attributes;
        let result = match &end {
            FragmentEnd::Syntax(_) => {
                probe_into(field, StopAt::new(fragment), limit, scope, attributes)
            }
            _ => probe_into(field, fragment, limit, scope, attributes),
        };
        match (result, end) {
            (Err(error), FragmentEnd::Syntax(syntax)) if is_push_point(&error) => {
                Err(Fail::Syntax(syntax))
            }
            (Err(error), _) => Err(Fail::Value(error)),
            (Ok(()), FragmentEnd::Complete) => Ok(()),
            (Ok(()), FragmentEnd::Syntax(syntax)) => Err(Fail::Syntax(syntax)),
            (Ok(()), FragmentEnd::Eof) => Err(Fail::Value(missed_end(&self.row.name))),
        }
    }

    fn begin_ignore(
        &mut self,
        start: &BytesStart<'_>,
        empty: bool,
        holder: Holder,
    ) -> Result<(), Fail> {
        self.ns.push(start, may_bind(start)).map_err(Fail::Value)?;
        if empty {
            self.ns.pop();
            return Ok(());
        }
        self.subtree_name.clear();
        self.subtree_name.push_str(start.name().as_ref());
        self.state = State::Ignore {
            holder,
            leading: true,
            depth: 0,
        };
        Ok(())
    }

    fn ignore_event(&mut self, event: &Event<'_>) -> Result<(), Fail> {
        let State::Ignore {
            holder,
            leading,
            depth,
        } = &mut self.state
        else {
            return Ok(());
        };
        *leading = false;
        match event {
            Event::Start(_) => *depth += 1,
            Event::End(_) => {
                if *depth == 0 {
                    let holder = *holder;
                    self.ns.pop();
                    self.state = holder_state(holder);
                } else {
                    *depth -= 1;
                }
            }
            Event::Eof => return Err(Fail::Value(missed_end(&self.subtree_name))),
            _ => {}
        }
        Ok(())
    }

    fn begin_set_aside(
        &mut self,
        start: &BytesStart<'_>,
        empty: bool,
        holder: Holder,
        capture: Option<RowField>,
    ) -> Result<(), Fail> {
        self.ns.push(start, may_bind(start)).map_err(Fail::Value)?;
        self.push(holder)?;
        if capture.is_some() {
            self.field_bytes.clear();
            let event = if empty {
                Event::Empty(start.borrow())
            } else {
                Event::Start(start.borrow())
            };
            write_event(&mut self.field_bytes, &event)?;
        }
        if empty {
            self.ns.pop();
            self.push(holder)?;
            if let Some(field) = capture {
                self.row
                    .replay
                    .push(Replay::Field(field, std::mem::take(&mut self.field_bytes)));
            }
            return Ok(());
        }
        self.state = State::SetAside {
            holder,
            depth: 0,
            run: false,
            capture,
        };
        Ok(())
    }

    fn set_aside_event(&mut self, event: &Event<'_>) -> Result<(), Fail> {
        let State::SetAside {
            holder,
            depth,
            run,
            capture,
        } = self.state
        else {
            return Ok(());
        };
        if capture.is_some() && !matches!(event, Event::Eof) {
            write_event(&mut self.field_bytes, event)?;
        }
        let mut run = run;
        let mut depth = depth;
        match event {
            Event::Text(_) | Event::CData(_) | Event::DocType(_) => {
                run |= !matches!(event, Event::DocType(_));
            }
            Event::GeneralRef(reference) => {
                self.reference.clear();
                push_reference(&mut self.reference, reference).map_err(Fail::Value)?;
                run = true;
            }
            Event::Start(start) | Event::Empty(start) => {
                if run {
                    self.push(holder)?;
                    run = false;
                }
                self.ns.push(start, may_bind(start)).map_err(Fail::Value)?;
                self.push(holder)?;
                if matches!(event, Event::Empty(_)) {
                    self.ns.pop();
                    self.push(holder)?;
                } else {
                    depth += 1;
                }
            }
            Event::End(_) => {
                if run {
                    self.push(holder)?;
                    run = false;
                }
                self.ns.pop();
                self.push(holder)?;
                if depth == 0 {
                    if let Some(field) = capture {
                        self.row
                            .replay
                            .push(Replay::Field(field, std::mem::take(&mut self.field_bytes)));
                    }
                    self.state = holder_state(holder);
                    return Ok(());
                }
                depth -= 1;
            }
            Event::Eof => {
                if run {
                    self.push(holder)?;
                }
                self.push(holder)?;
                return Err(Fail::Value(missed_end(self.holder_name(holder))));
            }
            _ => {}
        }
        self.state = State::SetAside {
            holder,
            depth,
            run,
            capture,
        };
        Ok(())
    }

    // ---- cells -------------------------------------------------------------

    fn begin_cell(&mut self, start: &BytesStart<'_>, empty: bool) -> Result<(), Fail> {
        let cell = &mut self.cell;
        cell.attributes = CellAttributes::default();
        cell.f = None;
        cell.v = None;
        cell.is = None;
        cell.is_t = None;
        cell.is_t_seen = false;
        cell.part = CellPart::Top;
        cell.level = usize::from(!empty);
        cell.scopes = 0;
        cell.text.clear();
        cell.version = self.version;
        cell.has_extra = false;
        self.scratch.clear();
        let event = if empty {
            Event::Empty(start.borrow())
        } else {
            Event::Start(start.borrow())
        };
        copy_event(&mut self.scratch, &event)?;
        self.state = State::Cell;
        let fast = self.cell_start(start);
        if !fast {
            return self.trigger();
        }
        if empty {
            return self.finish_cell();
        }
        Ok(())
    }

    /// The cell's own scope and attributes; `false` leaves the cell to
    /// serde.
    fn cell_start(&mut self, start: &BytesStart<'_>) -> bool {
        let (bind, nil) = hints(start);
        if nil || self.ns.push(start, bind).is_err() {
            return false;
        }
        self.cell.scopes = 1;
        let version = self.version;
        visit_attributes(start, &mut self.cell.attributes, |cell, attribute| {
            let key = attribute.key.as_ref();
            match attribute_key(key) {
                "r" => {
                    if cell.r.is_some() {
                        return Err(duplicate("@r"));
                    }
                    let value = attr_value(key, &attribute.value, version)?;
                    // What `parse_simple_str` yields for this type: the
                    // borrowed text goes to the visitor unchanged.
                    cell.r = Some(
                        CompactCellRef::new(&value)
                            .map_err(<DeError as serde::de::Error>::custom)?,
                    );
                }
                "s" => {
                    if cell.s.is_some() {
                        return Err(duplicate("@s"));
                    }
                    let value = attr_value(key, &attribute.value, version)?;
                    cell.s = Some(parse_simple_str(&value)?);
                }
                "t" => {
                    if cell.t.is_some() {
                        return Err(duplicate("@t"));
                    }
                    let value = attr_value(key, &attribute.value, version)?;
                    cell.t = Some(parse_simple_str(&value)?);
                }
                "cm" => {
                    if cell.cm.is_some() {
                        return Err(duplicate("@cm"));
                    }
                    let value = attr_value(key, &attribute.value, version)?;
                    cell.cm = Some(value.trim().parse().ok());
                }
                "vm" => {
                    if cell.vm.is_some() {
                        return Err(duplicate("@vm"));
                    }
                    let value = attr_value(key, &attribute.value, version)?;
                    cell.vm = Some(value.trim().parse().ok());
                }
                "ph" => {
                    if cell.ph.is_some() {
                        return Err(duplicate("@ph"));
                    }
                    let value = attr_value(key, &attribute.value, version)?;
                    cell.ph = Some(crate::boolean::parse(&value));
                }
                _ => {}
            }
            Ok(())
        })
        .is_ok()
    }

    /// Leave the current cell to serde: close the scopes the fast path
    /// opened and copy the remaining events.
    fn trigger(&mut self) -> Result<(), Fail> {
        for _ in 0..self.cell.scopes {
            self.ns.pop();
        }
        self.cell.scopes = 0;
        if self.cell.level == 0 {
            return self.run_fragment(FragmentEnd::Complete);
        }
        self.state = State::CellCopy;
        Ok(())
    }

    fn cell_copy_event(&mut self, event: Event<'_>) -> Result<(), Fail> {
        if matches!(event, Event::Eof) {
            return self.run_fragment(FragmentEnd::Eof);
        }
        copy_event(&mut self.scratch, &event)?;
        match &event {
            Event::Start(start) => {
                self.cell.level += 1;
                self.cell.has_extra |= is_captured(local_name(start.name().into_inner()));
            }
            Event::Empty(start) => {
                self.cell.has_extra |= is_captured(local_name(start.name().into_inner()));
            }
            Event::End(_) => {
                self.cell.level -= 1;
                if self.cell.level == 0 {
                    return self.run_fragment(FragmentEnd::Complete);
                }
            }
            _ => {}
        }
        Ok(())
    }

    fn cell_event(&mut self, event: Event<'_>) -> Result<(), Fail> {
        if matches!(event, Event::Eof) {
            self.trigger()?;
            return self.run_fragment(FragmentEnd::Eof);
        }
        copy_event(&mut self.scratch, &event)?;
        match &event {
            Event::Start(_) => self.cell.level += 1,
            Event::End(_) => self.cell.level -= 1,
            _ => {}
        }
        match self.cell_fast(&event) {
            Some(true) => self.finish_cell(),
            Some(false) => Ok(()),
            None => self.trigger(),
        }
    }

    /// One cell event on the fast path: `Some(true)` when the cell ended,
    /// `Some(false)` to continue, `None` to leave the cell to serde.
    fn cell_fast(&mut self, event: &Event<'_>) -> Option<bool> {
        let version = self.cell.version;
        match event {
            Event::Decl(_) | Event::DocType(_) => return None,
            Event::Comment(_) | Event::PI(_) => return Some(false),
            _ => {}
        }
        match self.cell.part {
            CellPart::Ignored(depth) => match event {
                Event::Start(_) => self.cell.part = CellPart::Ignored(depth + 1),
                Event::End(_) => {
                    if depth == 0 {
                        self.ns.pop();
                        self.cell.scopes -= 1;
                        self.cell.part = CellPart::Top;
                    } else {
                        self.cell.part = CellPart::Ignored(depth - 1);
                    }
                }
                _ => {}
            },
            CellPart::V | CellPart::F | CellPart::IsT => match event {
                Event::Text(text) => self.cell.text.push_str(&text.xml_content(version)),
                Event::CData(cdata) => self.cell.text.push_str(&cdata.xml_content(version)),
                Event::GeneralRef(reference) => {
                    push_reference(&mut self.cell.text, reference).ok()?;
                }
                Event::End(_) => {
                    self.ns.pop();
                    self.cell.scopes -= 1;
                    let text = std::mem::take(&mut self.cell.text);
                    match self.cell.part {
                        CellPart::V => {
                            self.cell.v = Some(text);
                            self.cell.part = CellPart::Top;
                        }
                        CellPart::F => {
                            if let Some(formula) = &mut self.cell.f {
                                if !text.bytes().all(is_xml_space) {
                                    formula.value = Some(crate::xstring::decode_owned(text));
                                }
                            }
                            self.cell.part = CellPart::Top;
                        }
                        _ => {
                            self.cell.is_t = Some(crate::xstring::decode_owned(text));
                            self.cell.part = CellPart::Is;
                        }
                    }
                }
                _ => return None,
            },
            CellPart::Is => match event {
                Event::Text(text) => {
                    if !text.bytes().all(is_xml_space) {
                        return None;
                    }
                }
                Event::CData(cdata) => {
                    if !cdata.as_bytes().iter().copied().all(is_xml_space) {
                        return None;
                    }
                }
                Event::GeneralRef(_) => return None,
                Event::Start(start) | Event::Empty(start) => {
                    let local = local_name(start.name().into_inner());
                    self.cell.has_extra |= is_captured(local);
                    if self.cell.is_t_seen || local != "t" || may_nil(start) {
                        return None;
                    }
                    self.cell.is_t_seen = true;
                    self.ns.push(start, may_bind(start)).ok()?;
                    if matches!(event, Event::Empty(_)) {
                        self.ns.pop();
                        self.cell.is_t = Some(String::new());
                    } else {
                        self.cell.scopes += 1;
                        self.cell.text.clear();
                        self.cell.part = CellPart::IsT;
                    }
                }
                Event::End(_) => {
                    self.ns.pop();
                    self.cell.scopes -= 1;
                    self.cell.is = Some(InlineString {
                        t: self.cell.is_t.take(),
                        ..Default::default()
                    });
                    self.cell.part = CellPart::Top;
                }
                _ => return None,
            },
            CellPart::Top => match event {
                Event::Text(_) | Event::CData(_) => {}
                Event::GeneralRef(reference) => {
                    self.reference.clear();
                    push_reference(&mut self.reference, reference).ok()?;
                }
                Event::Start(start) | Event::Empty(start) => {
                    let empty = matches!(event, Event::Empty(_));
                    return self.cell_child(start, empty, version).map(|()| false);
                }
                Event::End(_) => return Some(true),
                _ => return None,
            },
        }
        Some(false)
    }

    fn cell_child(
        &mut self,
        start: &BytesStart<'_>,
        empty: bool,
        version: XmlVersion,
    ) -> Option<()> {
        let local = local_name(start.name().into_inner());
        if local.starts_with('@') || local.starts_with('$') {
            return None;
        }
        let known = matches!(local, "v" | "f" | "is");
        if !known {
            self.cell.has_extra |= is_captured(local);
        }
        let (bind, nil) = hints(start);
        if known && nil {
            return None;
        }
        self.ns.push(start, bind).ok()?;
        self.cell.scopes += 1;
        match local {
            "v" => {
                if self.cell.v.is_some() {
                    return None;
                }
                self.cell.text.clear();
                self.cell.part = CellPart::V;
            }
            "f" => {
                if self.cell.f.is_some() {
                    return None;
                }
                let mut attributes = FormulaAttributes::default();
                visit_attributes(start, &mut attributes, |state, attribute| {
                    let key = attribute.key.as_ref();
                    let name = attribute_key(key);
                    let Some(index) = FORMULA_ATTRIBUTES.iter().position(|known| *known == name)
                    else {
                        return Ok(());
                    };
                    if state.seen & (1 << index) != 0 {
                        // The cell is left to serde, which words the error.
                        return Err(duplicate(FORMULA_ATTRIBUTES[index]));
                    }
                    state.seen |= 1 << index;
                    let value = attr_value(key, &attribute.value, version)?;
                    let formula = &mut state.formula;
                    match name {
                        "t" => formula.t = Some(value.into_owned()),
                        "ref" => formula.reference = Some(value.into_owned()),
                        "si" => formula.si = parse_simple_str(&value)?,
                        "r1" => formula.r1 = Some(Box::new(value.into_owned())),
                        "r2" => formula.r2 = Some(Box::new(value.into_owned())),
                        "aca" => formula.aca = crate::boolean::parse(&value),
                        "dt2D" => formula.dt2d = crate::boolean::parse(&value),
                        "dtr" => formula.dtr = crate::boolean::parse(&value),
                        "del1" => formula.del1 = crate::boolean::parse(&value),
                        "del2" => formula.del2 = crate::boolean::parse(&value),
                        "ca" => formula.ca = crate::boolean::parse(&value),
                        _ => formula.bx = crate::boolean::parse(&value),
                    }
                    Ok(())
                })
                .ok()?;
                self.cell.f = Some(attributes.formula);
                self.cell.text.clear();
                self.cell.part = CellPart::F;
            }
            "is" => {
                if self.cell.is.is_some() {
                    return None;
                }
                visit_attributes(start, &mut (), |(), _| Ok(())).ok()?;
                self.cell.is_t = None;
                self.cell.is_t_seen = false;
                self.cell.part = CellPart::Is;
            }
            _ => {
                self.cell.part = CellPart::Ignored(0);
            }
        }
        if empty {
            // An empty element is a start and an end tag.
            self.ns.pop();
            self.cell.scopes -= 1;
            match self.cell.part {
                CellPart::V => self.cell.v = Some(String::new()),
                CellPart::Is => {
                    self.cell.is = Some(InlineString {
                        ..Default::default()
                    });
                }
                _ => {}
            }
            self.cell.part = CellPart::Top;
        }
        Some(())
    }

    /// Remember the text of the cell that is about to be stored when it has
    /// content for [`Self::capture_extra_rows`].
    fn keep_extra_cell(&mut self) {
        if self.cell.has_extra {
            self.row.extra_text.extend_from_slice(&self.scratch);
            self.row.extra_cells.push(self.row.cells.len());
        }
    }

    fn finish_cell(&mut self) -> Result<(), Fail> {
        self.ns.pop();
        self.cell.scopes = 0;
        let attributes = std::mem::take(&mut self.cell.attributes);
        let t = attributes.t.unwrap_or_default();
        let mut v = self.cell.v.take();
        normalize_cell_value(t, &mut v);
        let cell = Cell {
            r: attributes.r.unwrap_or_default(),
            col: if attributes.r.is_some() {
                0
            } else {
                Cell::IMPLICIT
            },
            s: attributes.s.flatten(),
            t,
            rare: CellMeta {
                cm: attributes.cm.flatten().unwrap_or(0),
                vm: attributes.vm.flatten().unwrap_or(0),
                ph: attributes.ph.flatten().unwrap_or(false),
                ext_lst: None,
            }
            .boxed(),
            f: self.cell.f.take().map(Box::new),
            v,
            is: self.cell.is.take().map(Box::new),
        };
        self.keep_extra_cell();
        self.row.cells.push(cell);
        self.state = State::Row;
        Ok(())
    }

    /// Parse the copied cell with serde inside the row's own start tag, in
    /// the namespace scope of `sheetData` and with the set-aside room left.
    /// Without room, one cell and one text event are set aside first so
    /// that serde fails at the cell's first set-aside event.
    fn run_fragment(&mut self, end: FragmentEnd) -> Result<(), Fail> {
        let remaining = self.skip.remaining();
        self.fragment.clear();
        if self.cell.version == XmlVersion::Explicit1_1 {
            self.fragment.extend_from_slice(XML11_DECL);
        }
        self.fragment.extend_from_slice(&self.row.tag);
        let limit = match self.skip.limit() {
            None => None,
            Some(_) if remaining > 0 => NonZeroUsize::new(remaining),
            Some(_) => {
                let name = self.row.cell_list.as_deref().unwrap_or("c");
                self.fragment.push(b'<');
                self.fragment.extend_from_slice(name.as_bytes());
                self.fragment.extend_from_slice(b" r=\"A1\"/>z");
                NonZeroUsize::new(1)
            }
        };
        self.fragment.extend_from_slice(&self.scratch);
        if matches!(end, FragmentEnd::Complete) {
            self.fragment.extend_from_slice(b"</");
            self.fragment.extend_from_slice(self.row.name.as_bytes());
            self.fragment.push(b'>');
        }
        let scope = self.sheet_scope.as_ref();
        let result: Result<CellList, DeError> = match &end {
            FragmentEnd::Syntax(_) => parse_with(StopAt::new(&self.fragment), limit, scope),
            _ => parse_with(&self.fragment[..], limit, scope),
        };
        let full_limit = self.skip.limit();
        let remap = |error: DeError| match (error, full_limit) {
            (DeError::TooManyEvents(_), Some(limit)) => DeError::TooManyEvents(limit),
            (error, _) => error,
        };
        match (result, end) {
            (Err(error), FragmentEnd::Syntax(syntax)) if is_push_point(&error) => {
                Err(Fail::Syntax(syntax))
            }
            (Err(error), _) => Err(Fail::Value(remap(error))),
            (Ok(mut list), FragmentEnd::Complete) => {
                let cell = list
                    .cells
                    .pop()
                    .ok_or_else(|| Fail::Value(missed_end(&self.row.name)))?;
                self.keep_extra_cell();
                self.row.cells.push(cell);
                self.state = State::Row;
                Ok(())
            }
            (Ok(_), FragmentEnd::Syntax(syntax)) => Err(Fail::Syntax(syntax)),
            (Ok(_), FragmentEnd::Eof) => Err(Fail::Value(missed_end(&self.row.name))),
        }
    }
}

fn holder_state(holder: Holder) -> State {
    match holder {
        Holder::SheetData => State::SheetData,
        Holder::Row => State::Row,
    }
}

/// `rows` with the content that serde ignores in `document`, the worksheet
/// document they were read from, and the list their extensions refer to.
/// `namespace` is the default namespace of the worksheet.
fn capture_rows(
    rows: Vec<Row>,
    namespace: &str,
    document: &[u8],
) -> Result<(Vec<Row>, Vec<XmlFragment>), DeError> {
    let mut worksheet = WorksheetXml {
        xmlns: namespace.to_string(),
        sheet_data: SheetData { rows },
        ..Default::default()
    };
    capture_into(&mut worksheet, document)?;
    Ok((worksheet.sheet_data.rows, worksheet.row_extensions))
}

/// Parse `field` from a probe document and store it in `attributes`.
fn probe_into<B: BufRead>(
    field: RowField,
    reader: B,
    limit: Option<NonZeroUsize>,
    scope: Option<&NamespaceResolver>,
    attributes: &mut RowAttributes,
) -> Result<(), DeError> {
    match field {
        RowField::R => {
            let number = parse_with::<_, ProbeR>(reader, limit, scope)?.value;
            attributes.r = Some(explicit_row_number(number));
        }
        RowField::S => attributes.s = Some(parse_with::<_, ProbeS>(reader, limit, scope)?.value),
        RowField::CustomFormat => {
            attributes.custom_format =
                Some(parse_with::<_, ProbeCustomFormat>(reader, limit, scope)?.value);
        }
        RowField::Ht => attributes.ht = Some(parse_with::<_, ProbeHt>(reader, limit, scope)?.value),
        RowField::Hidden => {
            attributes.hidden = Some(parse_with::<_, ProbeHidden>(reader, limit, scope)?.value);
        }
        RowField::CustomHeight => {
            attributes.custom_height =
                Some(parse_with::<_, ProbeCustomHeight>(reader, limit, scope)?.value);
        }
        RowField::OutlineLevel => {
            attributes.outline_level =
                Some(parse_with::<_, ProbeOutlineLevel>(reader, limit, scope)?.value);
        }
        RowField::Collapsed => {
            attributes.collapsed =
                Some(parse_with::<_, ProbeCollapsed>(reader, limit, scope)?.value);
        }
        RowField::ThickTop => {
            attributes.thick_top =
                Some(parse_with::<_, ProbeThickTop>(reader, limit, scope)?.value);
        }
        RowField::ThickBot => {
            attributes.thick_bot =
                Some(parse_with::<_, ProbeThickBot>(reader, limit, scope)?.value);
        }
        RowField::Ph => {
            attributes.ph = Some(parse_with::<_, ProbePh>(reader, limit, scope)?.value);
        }
    }
    Ok(())
}
