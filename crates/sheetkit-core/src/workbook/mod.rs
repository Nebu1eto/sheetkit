//! Workbook file I/O: reading and writing `.xlsx` files.
//!
//! An `.xlsx` file is a ZIP archive containing XML parts. This module provides
//! [`Workbook`] which holds the parsed XML structures in memory and can
//! serialize them back to a valid `.xlsx` file.

use std::collections::{HashMap, HashSet};
use std::io::{Read as _, Write as _};
use std::path::Path;
use std::sync::{Arc, Mutex, OnceLock, PoisonError};

use serde::Serialize;
use sheetkit_xml::chart::ChartSpace;
use sheetkit_xml::comments::Comments;
use sheetkit_xml::content_types::{
    mime_types, ContentTypeDefault, ContentTypeOverride, ContentTypes,
};

/// The OOXML package format, determined by the workbook content type in
/// `[Content_Types].xml`. Controls which content type string is emitted for
/// `xl/workbook.xml` on save.
#[derive(Debug, Default, Clone, Copy, PartialEq, Eq)]
pub enum WorkbookFormat {
    /// Standard spreadsheet (.xlsx).
    #[default]
    Xlsx,
    /// Macro-enabled spreadsheet (.xlsm).
    Xlsm,
    /// Template (.xltx).
    Xltx,
    /// Macro-enabled template (.xltm).
    Xltm,
    /// Macro-enabled add-in (.xlam).
    Xlam,
}

impl WorkbookFormat {
    /// Infer the format from a workbook content type string found in
    /// `[Content_Types].xml`.
    pub fn from_content_type(ct: &str) -> Option<Self> {
        match ct {
            mime_types::WORKBOOK => Some(Self::Xlsx),
            mime_types::WORKBOOK_MACRO => Some(Self::Xlsm),
            mime_types::WORKBOOK_TEMPLATE => Some(Self::Xltx),
            mime_types::WORKBOOK_TEMPLATE_MACRO => Some(Self::Xltm),
            mime_types::WORKBOOK_ADDIN_MACRO => Some(Self::Xlam),
            _ => None,
        }
    }

    /// Infer the format from a file extension (case-insensitive, without the
    /// leading dot). Returns `None` for unrecognized extensions.
    pub fn from_extension(ext: &str) -> Option<Self> {
        match ext.to_ascii_lowercase().as_str() {
            "xlsx" => Some(Self::Xlsx),
            "xlsm" => Some(Self::Xlsm),
            "xltx" => Some(Self::Xltx),
            "xltm" => Some(Self::Xltm),
            "xlam" => Some(Self::Xlam),
            _ => None,
        }
    }

    /// Return the OOXML content type string for this format.
    pub fn content_type(self) -> &'static str {
        match self {
            Self::Xlsx => mime_types::WORKBOOK,
            Self::Xlsm => mime_types::WORKBOOK_MACRO,
            Self::Xltx => mime_types::WORKBOOK_TEMPLATE,
            Self::Xltm => mime_types::WORKBOOK_TEMPLATE_MACRO,
            Self::Xlam => mime_types::WORKBOOK_ADDIN_MACRO,
        }
    }
}

use sheetkit_xml::drawing::MarkerType;
use sheetkit_xml::relationships::{self, rel_types, Relationship, Relationships};
use sheetkit_xml::shared_strings::Sst;
use sheetkit_xml::styles::StyleSheet;
use sheetkit_xml::workbook::{WorkbookProtection, WorkbookXml};
use sheetkit_xml::worksheet::{Cell, CellFormula, CellTypeTag, DrawingRef, Row, WorksheetXml};
use zip::write::SimpleFileOptions;
use zip::CompressionMethod;

use crate::cell::CellValue;
use crate::chart::ChartConfig;
use crate::comment::CommentConfig;
use crate::conditional::ConditionalFormatRule;
use crate::error::{Error, Result};
use crate::formula::shared::SharedFormulaIndex;
use crate::image::ImageConfig;
use crate::pivot::{PivotTableConfig, PivotTableInfo};
use crate::protection::WorkbookProtectionConfig;
use crate::sst::SharedStringTable;
use crate::threaded_comment::{PersonData, PersonInput, ThreadedCommentData, ThreadedCommentInput};
use crate::utils::cell_ref::{cell_name_to_coordinates, column_name_to_number};
use crate::validation::DataValidationConfig;
use crate::workbook_paths::{
    default_relationships, part_number, relationship_part_path, relative_relationship_target,
    resolve_relationship_target, sheet_relationships, SheetKind,
};

mod array_members;
#[path = "aux_parts.rs"]
pub(crate) mod aux;
pub(crate) mod budget;
mod cell_ops;
mod data;
mod drawing;
mod drawing_doc;
mod features;
mod io;
pub mod open_options;
pub(crate) mod package_reader;
mod raw_chart;
mod ref_holders;
#[cfg(test)]
mod shared_index_tests;
mod sheet_drawings;
mod sheet_links;
mod sheet_ops;
mod source;
#[cfg(test)]
mod trust_tests;

pub use budget::OpenLimits;
pub use open_options::{AuxParts, DateInterpretation, OpenOptions, ReadMode};
pub(crate) use source::PackageSource;

struct WorksheetSpoolWriter {
    writer: std::io::BufWriter<std::fs::File>,
    error: Option<Error>,
    written: u64,
    limit: u64,
}

impl std::fmt::Write for WorksheetSpoolWriter {
    fn write_str(&mut self, value: &str) -> std::fmt::Result {
        use std::io::Write as _;
        if self.error.is_some() {
            return Err(std::fmt::Error);
        }
        let amount = u64::try_from(value.len()).unwrap_or(u64::MAX);
        let observed = self.written.saturating_add(amount);
        if observed > self.limit {
            let metadata = crate::resource::ResourceLimitError::exceeded(
                crate::resource::ResourceOperation::StreamRead,
                crate::resource::ResourceCategory::Streaming,
                crate::resource::ResourceDimension::XmlBytes,
                self.limit,
                self.limit.saturating_add(1),
                Some(crate::resource::ResourceStage::Serialize),
            )
            .expect("worksheet spool overflow must exceed its finite limit");
            self.error = Some(Error::ResourceLimitExceeded(metadata));
            return Err(std::fmt::Error);
        }
        if let Err(error) = self.writer.write_all(value.as_bytes()) {
            self.error = Some(Error::Io(error));
            return Err(std::fmt::Error);
        }
        self.written = observed;
        Ok(())
    }
}

fn spool_worksheet_xml(worksheet: &WorksheetXml, limit: u64) -> Result<std::fs::File> {
    use serde::Serialize as _;
    use std::io::{Seek as _, Write as _};

    let file = tempfile::tempfile()?;
    let mut output = WorksheetSpoolWriter {
        writer: std::io::BufWriter::new(file),
        error: None,
        written: 0,
        limit,
    };
    let result = worksheet.serialize(quick_xml::se::Serializer::new(&mut output));
    if let Some(error) = output.error {
        return Err(error);
    }
    result.map_err(|error| Error::XmlParse(error.to_string()))?;
    output.writer.flush()?;
    let mut file = output
        .writer
        .into_inner()
        .map_err(|error| Error::Io(error.into_error()))?;
    file.seek(std::io::SeekFrom::Start(0))?;
    Ok(file)
}

#[cfg(test)]
thread_local! {
    /// How often this thread has read a source sheet for one of its elements.
    static SPOOLED_SHEETS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

/// Whether a sheet has notes or form controls, which are drawn by VML.
fn has_note_relationship(relationships: &[Relationship]) -> bool {
    relationships.iter().any(|relationship| {
        relationship.rel_type == rel_types::COMMENTS
            || relationship.rel_type == rel_types::CONTROL_PROPERTIES
    })
}

/// Helper to initialize an `OnceLock<WorksheetXml>` with a value at
/// construction time. Avoids repeating the `set`+`unwrap` pattern.
pub(crate) fn initialized_lock(ws: WorksheetXml) -> OnceLock<WorksheetXml> {
    let lock = OnceLock::new();
    let _ = lock.set(ws);
    lock
}

/// XML declaration prepended to every XML part in the package.
const XML_DECLARATION: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;

/// In-memory representation of an `.xlsx` workbook.
pub struct Workbook {
    format: WorkbookFormat,
    content_types: ContentTypes,
    package_rels: Relationships,
    workbook_xml: WorkbookXml,
    /// Original `xl/workbook.xml` bytes retained for clean-owner passthrough.
    raw_workbook_xml: Option<Vec<u8>>,
    /// Typed state parsed from `raw_workbook_xml`, used for save-time dirty detection.
    workbook_xml_baseline: Option<WorkbookXml>,
    workbook_rels: Relationships,
    /// Per-sheet worksheet XML, stored as `(name, OnceLock<WorksheetXml>)`.
    /// When a sheet is eagerly parsed, the `OnceLock` is initialized at open
    /// time. When a sheet is deferred in lazy mode, the lock is empty and the
    /// first call to [`worksheet_ref`] or [`worksheet_mut`] hydrates it on
    /// demand from `package_source`. In either case the original bytes stay
    /// in `package_source` and are not copied into `raw_sheet_xml`.
    worksheets: Vec<(String, OnceLock<WorksheetXml>)>,
    /// Package path of each sheet part, parallel to `worksheets`. Resolved
    /// from the workbook relationships when a sheet is opened or added.
    sheet_paths: Vec<String>,
    /// Kind of each sheet, parallel to `worksheets`. Sheets that are not
    /// worksheets are opaque: package-backed, never included, materialized or
    /// dirty, and represented by an empty placeholder in `worksheets`.
    sheet_kinds: Vec<SheetKind>,
    stylesheet: crate::style::StyleTables,
    sst_runtime: SharedStringTable,
    /// Per-sheet comments, parallel to the `worksheets` vector.
    sheet_comments: Vec<Option<Comments>>,
    /// Charts created in this session: (zip path like "xl/charts/chart1.xml",
    /// ChartSpace data).
    charts: Vec<(String, ChartSpace)>,
    /// Chart parts read from a package, always as their XML: the typed model
    /// lacks most of what a chart can hold.
    raw_charts: Vec<(String, Vec<u8>)>,
    /// Drawing parts: (zip path like "xl/drawings/drawing1.xml", indexed XML).
    drawings: Vec<(String, drawing_doc::DrawingDoc)>,
    /// Original bytes for chart and relationship parts, and for drawings that
    /// cannot be read. Clean entries take precedence over typed serialization
    /// on save.
    raw_graph_parts: HashMap<String, Vec<u8>>,
    /// Graph part paths whose typed owner was mutated after opening.
    dirty_graph_parts: HashSet<String>,
    /// Image parts: (zip path like "xl/media/image1.png", raw bytes).
    images: Vec<(String, Vec<u8>)>,
    /// Part numbers in use, by name prefix and suffix, for the parts that
    /// [`allocate_graph_part_path`](Self::allocate_graph_part_path) names.
    part_numbers: HashMap<(String, String), sheet_ops::PartNumbers>,
    /// Maps sheet index -> drawing index in `drawings`.
    worksheet_drawings: HashMap<usize, usize>,
    /// Per-sheet worksheet relationship files, with the hyperlink indexes.
    worksheet_rels: sheet_links::SheetRelationships,
    /// Per-drawing relationship files: drawing_index -> Relationships.
    drawing_rels: HashMap<usize, Relationships>,
    /// Core document properties (docProps/core.xml).
    core_properties: Option<sheetkit_xml::doc_props::CoreProperties>,
    /// Extended/application properties (docProps/app.xml).
    app_properties: Option<sheetkit_xml::doc_props::ExtendedProperties>,
    /// Custom properties (docProps/custom.xml).
    custom_properties: Option<sheetkit_xml::doc_props::CustomProperties>,
    /// Original document-property bytes keyed independently by ZIP path.
    raw_doc_props: HashMap<String, Vec<u8>>,
    /// Document-property paths whose typed owner was mutated after opening.
    dirty_doc_props: HashSet<String>,
    /// Pivot table parts: (zip path, PivotTableDefinition data).
    pivot_tables: Vec<(String, sheetkit_xml::pivot_table::PivotTableDefinition)>,
    /// Pivot cache definition parts: (zip path, PivotCacheDefinition data).
    pivot_cache_defs: Vec<(String, sheetkit_xml::pivot_cache::PivotCacheDefinition)>,
    /// Pivot cache records parts: (zip path, PivotCacheRecords data).
    pivot_cache_records: Vec<(String, sheetkit_xml::pivot_cache::PivotCacheRecords)>,
    /// Raw theme XML bytes from xl/theme/theme1.xml (preserved for round-trip).
    theme_xml: Option<Vec<u8>>,
    /// Parsed theme colors from the theme XML.
    theme_colors: sheetkit_xml::theme::ThemeColors,
    /// Per-sheet sparkline configurations, parallel to the `worksheets` vector.
    sheet_sparklines: Vec<Vec<crate::sparkline::SparklineConfig>>,
    /// Whether `sheet_sparklines` holds the sparklines of each sheet. While it
    /// does not, only the sheet's extension list holds them.
    sheet_sparklines_hydrated: Vec<bool>,
    /// Per-sheet VML drawing bytes (for legacy comment rendering), parallel to `worksheets`.
    /// `None` means no VML part exists for that sheet.
    sheet_vml: sheet_drawings::SheetDrawings,
    /// ZIP entries not recognized by the parser, preserved for round-trip fidelity.
    /// Each entry is (zip_path, raw_bytes).
    unknown_parts: Vec<(String, Vec<u8>)>,
    /// Typed index of auxiliary parts deferred during Lazy/Stream open.
    /// Stores raw bytes grouped by category (comments, charts, doc props, etc.)
    /// and supports on-demand hydration with dirty tracking.
    deferred_parts: aux::DeferredAuxParts,
    /// Raw VBA project binary blob (`xl/vbaProject.bin`), preserved for round-trip
    /// and used for VBA module extraction. `None` for non-macro workbooks.
    vba_blob: Option<Vec<u8>>,
    /// Table parts: (zip path like "xl/tables/table1.xml", TableXml data, sheet_index).
    tables: Vec<(String, sheetkit_xml::table::TableXml, usize)>,
    /// Sheet XML bytes held in memory, parallel to `worksheets`. When set,
    /// they take the place of the part in `package_source`. Opened sheets
    /// start with `None`, because a clean save copies their package entry.
    raw_sheet_xml: Vec<Option<Vec<u8>>>,
    /// Per-sheet dirty flag, parallel to `worksheets`. A sheet is marked
    /// dirty when it is mutated (via `worksheet_mut`, `set_cell_value`, etc.).
    /// Clean sheets with available raw bytes are written via passthrough on
    /// save, avoiding serialization overhead.
    sheet_dirty: Vec<bool>,
    /// Whether each sheet was included by `OpenOptions::sheets`.
    /// Excluded sheets keep an empty typed placeholder while their original
    /// compressed package entry remains available for clean passthrough.
    sheet_included: Vec<bool>,
    /// Whether the `OnceLock` is known to contain the complete typed worksheet
    /// rather than an empty placeholder used for an excluded sheet or the first
    /// rows read under `sheet_rows_limit`.
    sheet_materialized: Vec<bool>,
    /// Whether the sheet still maps to an entry in `package_source`.
    /// Newly created or copied sheets must never fall back to that archive.
    sheet_package_backed: Vec<bool>,
    /// Slicer definition parts: (zip path, SlicerDefinitions data).
    slicer_defs: Vec<(String, sheetkit_xml::slicer::SlicerDefinitions)>,
    /// Slicer cache definition parts: (zip path, raw XML string).
    slicer_caches: Vec<(String, sheetkit_xml::slicer::SlicerCacheDefinition)>,
    /// Per-sheet threaded comments (Excel 2019+), parallel to the `worksheets` vector.
    sheet_threaded_comments: Vec<Option<sheetkit_xml::threaded_comment::ThreadedComments>>,
    /// Person list shared across all sheets (for threaded comment authors).
    person_list: sheetkit_xml::threaded_comment::PersonList,
    /// Per-sheet form control configurations, parallel to `worksheets`.
    sheet_form_controls: Vec<Vec<crate::control::FormControlConfig>>,
    /// Tracks sheets whose control graph was intentionally changed.
    sheet_controls_dirty: Vec<bool>,
    /// O(1) sheet name -> index lookup cache. Must be kept in sync with
    /// `worksheets` via [`rebuild_sheet_index`].
    sheet_name_index: HashMap<String, usize>,
    /// Streamed sheet data keyed by sheet index. During save, these sheets
    /// are written by streaming from their temp files instead of serializing
    /// the (empty placeholder) WorksheetXml.
    streamed_sheets: HashMap<usize, crate::stream::StreamedSheetData>,
    /// Shared formulas by sheet index, collected on demand. An entry exists
    /// only while the formulas of its sheet are unchanged.
    shared_formulas: Mutex<HashMap<usize, Arc<SharedFormulaIndex>>>,
    /// The cells that array formulas fill, which no write may change one by one.
    array_ranges: array_members::ArrayRanges,
    /// Backing storage for the xlsx package, retained for lazy part access.
    package_source: Option<PackageSource>,
    /// Read mode used when this workbook was opened.
    read_mode: ReadMode,
    /// Optional row limit from `OpenOptions::sheet_rows`. It applies to a sheet
    /// until an operation that can change the sheet loads all of its rows; see
    /// [`Self::read_row_limit`].
    sheet_rows_limit: Option<u32>,
    /// Controls whether number cells carrying a date-like number format
    /// should be surfaced as [`CellValue::Date`](crate::cell::CellValue::Date).
    /// Sourced from [`OpenOptions::date_interpretation`].
    date_interpretation: DateInterpretation,
    /// Encryption scheme of the container this workbook was opened from;
    /// `None` when it was not opened from an encrypted container.
    #[cfg(feature = "encryption")]
    encryption_type: Option<crate::crypt::EncryptionType>,
    /// Limits requested at open, kept so that raising trust keeps explicit
    /// values. Default for workbooks that were not opened.
    limit_request: crate::trust::LimitRequest,
    /// Limits resolved for the workbook's trust level, which they record.
    limits: crate::trust::LimitProfile,
}

impl Workbook {
    /// Return the detected or assigned workbook format.
    pub fn format(&self) -> WorkbookFormat {
        self.format
    }

    /// Return the trust level: [`Trust::Untrusted`](crate::trust::Trust)
    /// for opened files unless
    /// [`OpenOptions::trust`](crate::workbook::OpenOptions::trust) says
    /// otherwise, [`Trust::Trusted`](crate::trust::Trust) for
    /// [`Workbook::new`].
    pub fn trust(&self) -> crate::trust::Trust {
        self.limits.trust
    }

    /// Raise the trust level. Every operation started afterwards uses the
    /// limits of `trust`; limits set explicitly at open keep their values,
    /// and checks already made during open stay final. The same level is a
    /// no-op. Lowering returns [`Error::InvalidArgument`] and leaves the
    /// workbook unchanged.
    pub fn set_trust(&mut self, trust: crate::trust::Trust) -> Result<()> {
        self.limits = self.limits.raised(trust, &self.limit_request)?;
        Ok(())
    }

    /// Limits for parts of the package read after open, such as lazily
    /// hydrated worksheets, resolved for the workbook's trust level.
    pub fn default_open_limits(&self) -> OpenLimits {
        self.limits().open
    }

    /// Encryption limits used by encrypted saves of this workbook.
    #[cfg(feature = "encryption")]
    pub fn default_crypt_limits(&self) -> crate::crypt::CryptLimits {
        self.limits().crypt
    }

    /// VBA limits used by
    /// [`Workbook::get_vba_modules`](crate::workbook::Workbook::get_vba_modules).
    pub fn default_vba_limits(&self) -> crate::vba::VbaLimits {
        self.limits().vba
    }

    /// Save limits used by saves without explicit limits.
    pub fn default_save_limits(&self) -> crate::save::SaveLimits {
        self.limits().save
    }

    /// Limits for new stream writers without explicit limits.
    pub fn default_stream_limits(&self) -> crate::save::StreamLimits {
        self.limits().stream
    }

    /// Limits for traversals without explicit limits.
    pub fn default_traversal_limits(&self) -> crate::traversal::TraversalLimits {
        self.limits().traversal
    }

    /// Limits for formula parsing, mutation and calculation without explicit
    /// limits.
    pub fn default_formula_limits(&self) -> crate::formula::FormulaLimits {
        self.limits().formula
    }

    /// Every limit the workbook's operations inherit.
    pub(crate) fn limits(&self) -> &crate::trust::LimitProfile {
        &self.limits
    }

    /// Enter the typed element budget and skipped-event budget of the
    /// current limits for auxiliary parts parsed after open. Returns `None`
    /// when an enclosing operation already holds a budget, which then
    /// applies.
    pub(crate) fn aux_parse_scope(
        &self,
    ) -> Option<sheetkit_xml::element_budget::ElementBudgetScope> {
        sheetkit_xml::element_budget::ElementBudgetScope::enter_if_absent_with(
            self.limits.open.parsed_element_bytes,
            self.limits.event_buffer,
        )
    }

    /// Ceiling for serializing a dirty or new worksheet into a
    /// streaming-reader spool, from the current open limits.
    fn worksheet_spool_limit(&self) -> u64 {
        self.limits
            .open
            .xml_bytes
            .min(self.limits.open.entry_actual_bytes)
    }

    /// Return the encryption scheme of the container this workbook was
    /// opened from, or `None` when it was not opened with a password.
    ///
    /// [`EncryptionType::Standard`](crate::crypt::EncryptionType::Standard)
    /// has no integrity check, so its contents are not authenticated. The
    /// value does not change on save; encrypted saves always use Agile
    /// Encryption.
    #[cfg(feature = "encryption")]
    pub fn encryption_type(&self) -> Option<crate::crypt::EncryptionType> {
        self.encryption_type
    }

    /// Set the workbook format. This determines the content type written for
    /// `xl/workbook.xml` on save.
    pub fn set_format(&mut self, format: WorkbookFormat) {
        self.format = format;
    }

    /// Get the 0-based index of a worksheet by name. O(1) via HashMap.
    ///
    /// Rejects a chart, dialog or macro sheet, whose content cannot be read
    /// or edited, so that every operation on a named sheet does so by
    /// default. Use [`Self::any_sheet_index`] for operations that touch only
    /// the sheet's entry in the workbook part.
    pub(crate) fn sheet_index(&self, sheet: &str) -> Result<usize> {
        let idx = self.any_sheet_index(sheet)?;
        self.reject_opaque_sheet(idx)?;
        Ok(idx)
    }

    /// Get the 0-based index of a sheet of any kind by name.
    pub(crate) fn any_sheet_index(&self, sheet: &str) -> Result<usize> {
        self.sheet_name_index
            .get(sheet)
            .copied()
            .ok_or_else(|| Error::SheetNotFound {
                name: sheet.to_string(),
            })
    }

    /// Kind of the sheet at `idx`.
    pub(crate) fn sheet_kind(&self, idx: usize) -> SheetKind {
        self.sheet_kinds
            .get(idx)
            .copied()
            .unwrap_or(SheetKind::Worksheet)
    }

    /// Fail unless the sheet at `idx` is a worksheet.
    #[inline]
    pub(crate) fn reject_opaque_sheet(&self, idx: usize) -> Result<()> {
        match self.sheet_kind(idx) {
            SheetKind::Worksheet => Ok(()),
            kind => Err(self.opaque_sheet_error(idx, kind)),
        }
    }

    #[cold]
    fn opaque_sheet_error(&self, idx: usize, kind: SheetKind) -> Error {
        Error::InvalidArgument(format!(
            "sheet '{}' is a {} and cannot be read or edited",
            self.worksheets[idx].0,
            kind.label()
        ))
    }

    /// Discard streamed backing for an explicitly whole-sheet replacement.
    pub(crate) fn invalidate_streamed(&mut self, idx: usize) {
        self.streamed_sheets.remove(&idx);
    }

    /// Reject mutations that cannot preserve streamed rows.
    pub(crate) fn reject_streamed_mutation(&self, idx: usize) -> Result<()> {
        if self.streamed_sheets.contains_key(&idx) {
            return Err(Error::StreamedSheetMutation {
                sheet: self.worksheets[idx].0.clone(),
            });
        }
        Ok(())
    }

    /// Mark a worksheet as dirty (modified). Dirty sheets are always
    /// serialized on save, even if raw bytes exist. Clean sheets can use
    /// raw-byte passthrough for zero-cost round-trip.
    pub(crate) fn mark_sheet_dirty(&mut self, idx: usize) {
        self.forget_shared_formulas(idx);
        self.mark_sheet_dirty_keeping_groups(idx);
    }

    /// [`Self::mark_sheet_dirty`] for an edit that neither moves a cell nor
    /// changes one that holds the text of a shared formula. When it writes
    /// formulas, also call [`Self::note_written_formula`].
    fn mark_sheet_dirty_keeping_groups(&mut self, idx: usize) {
        debug_assert_eq!(
            self.sheet_kind(idx),
            SheetKind::Worksheet,
            "an opaque sheet has no typed content to save"
        );
        if self.holds_limited_rows(idx) {
            // The edit is kept outside the worksheet model. Without the model,
            // reads and the save parse the complete sheet.
            self.worksheets[idx].1.take();
            self.forget_shared_formulas(idx);
            self.array_ranges.forget(idx);
            self.worksheet_rels.forget_links(idx);
        }
        if idx < self.sheet_dirty.len() {
            self.sheet_dirty[idx] = true;
        }
    }

    /// Row limit for reading the sheet at `idx`: `OpenOptions::sheet_rows`
    /// until an operation that can change the sheet has loaded all of it.
    fn read_row_limit(&self, idx: usize) -> Option<u32> {
        let is_set = |flags: &[bool]| flags.get(idx).copied().unwrap_or(false);
        let is_complete = is_set(&self.sheet_dirty) || is_set(&self.sheet_materialized);
        self.sheet_rows_limit.filter(|_| !is_complete)
    }

    /// Whether the loaded worksheet at `idx` may lack rows because of the
    /// `sheet_rows` limit. Such a worksheet is always unchanged.
    fn holds_limited_rows(&self, idx: usize) -> bool {
        self.read_row_limit(idx).is_some() && self.worksheets[idx].1.get().is_some()
    }

    /// The shared formulas of the sheet at `idx`, collected once and kept until
    /// a mutation of the sheet can change them. Deferred sheets are hydrated.
    pub(crate) fn shared_formula_index(&self, idx: usize) -> Result<Arc<SharedFormulaIndex>> {
        let kept = || {
            self.shared_formulas
                .lock()
                .unwrap_or_else(PoisonError::into_inner)
        };
        if let Some(index) = kept().get(&idx) {
            return Ok(Arc::clone(index));
        }
        let worksheet = self.worksheet_ref_by_index(idx)?;
        let index = Arc::new(crate::formula::shared::build_index(worksheet));
        kept().insert(idx, Arc::clone(&index));
        Ok(index)
    }

    /// Drop what [`Self::shared_formula_index`] keeps for the sheet at `idx`,
    /// because its formulas change.
    fn forget_shared_formulas(&mut self, idx: usize) {
        self.shared_formulas
            .get_mut()
            .unwrap_or_else(PoisonError::into_inner)
            .remove(&idx);
    }

    /// Keep [`Self::shared_formula_index`] of the sheet at `idx` right when
    /// ordinary formulas are written to cells of it. `names_a_sheet` is whether
    /// the text of one of them contains `!`.
    fn note_written_formula(&mut self, idx: usize, names_a_sheet: bool) {
        let kept = self
            .shared_formulas
            .get_mut()
            .unwrap_or_else(PoisonError::into_inner);
        if names_a_sheet && kept.get(&idx).is_some_and(|index| !index.names_a_sheet()) {
            kept.remove(&idx);
        }
    }

    pub(crate) fn remember_raw_graph_part(&mut self, path: String, bytes: Vec<u8>) {
        self.raw_graph_parts.insert(path, bytes);
    }

    pub(crate) fn mark_graph_part_dirty(&mut self, path: &str) {
        self.dirty_graph_parts.insert(path.to_string());
    }

    pub(crate) fn mark_drawing_relationships_dirty(&mut self, drawing_idx: usize) {
        if let Some((path, _)) = self.drawings.get(drawing_idx) {
            self.dirty_graph_parts.insert(relationship_part_path(path));
        }
    }

    pub(crate) fn remove_graph_part(&mut self, path: &str) {
        self.raw_graph_parts.remove(path);
        self.dirty_graph_parts.remove(path);
    }

    fn clean_raw_graph_part(&self, path: &str) -> Option<&[u8]> {
        if self.dirty_graph_parts.contains(path) {
            None
        } else {
            self.raw_graph_parts.get(path).map(Vec::as_slice)
        }
    }

    pub(crate) fn remember_raw_doc_prop(&mut self, path: String, bytes: Vec<u8>) {
        self.raw_doc_props.insert(path, bytes);
    }

    pub(crate) fn mark_doc_prop_dirty(&mut self, path: &str) {
        self.dirty_doc_props.insert(path.to_string());
    }

    fn clean_raw_doc_prop(&self, path: &str) -> Option<&[u8]> {
        if self.dirty_doc_props.contains(path) {
            None
        } else {
            self.raw_doc_props.get(path).map(Vec::as_slice)
        }
    }

    /// Check whether a sheet has been marked dirty since opening.
    #[cfg(test)]
    pub(crate) fn is_sheet_dirty(&self, idx: usize) -> bool {
        self.sheet_dirty.get(idx).copied().unwrap_or(false)
    }

    /// Change the worksheet XML of the named sheet with `edit`, which must leave it
    /// as it was when it returns an error. The sheet is marked as dirty only after
    /// `edit` succeeded, so that a save writes it as it was read after a refused
    /// change.
    ///
    /// Streamed sheets are rejected as in [`Self::worksheet_mut`].
    pub(crate) fn edit_worksheet<T>(
        &mut self,
        sheet: &str,
        edit: impl FnOnce(&mut WorksheetXml) -> Result<T>,
    ) -> Result<T> {
        let idx = self.sheet_index(sheet)?;
        self.reject_streamed_mutation(idx)?;
        self.ensure_hydrated(idx)?;
        let edited = edit(self.worksheets[idx].1.get_mut().unwrap())?;
        self.mark_sheet_dirty(idx);
        Ok(edited)
    }

    /// Get a mutable reference to the worksheet XML for the named sheet, for a
    /// change that cannot fail; use [`Self::edit_worksheet`] for one that can.
    ///
    /// Random-access mutation of streamed sheets is rejected because their
    /// backing rows are not materialized in this worksheet XML.
    pub(crate) fn worksheet_mut(&mut self, sheet: &str) -> Result<&mut WorksheetXml> {
        let idx = self.sheet_index(sheet)?;
        self.reject_streamed_mutation(idx)?;
        self.ensure_hydrated(idx)?;
        self.mark_sheet_dirty(idx);
        Ok(self.worksheets[idx].1.get_mut().unwrap())
    }

    /// Get an immutable reference to the worksheet XML for the named sheet.
    /// Deferred sheets are hydrated lazily via `OnceLock`.
    pub(crate) fn worksheet_ref(&self, sheet: &str) -> Result<&WorksheetXml> {
        let idx = self.sheet_index(sheet)?;
        self.worksheet_ref_by_index(idx)
    }

    /// Get an immutable reference to the worksheet XML by index.
    /// Deferred sheets are hydrated lazily via `OnceLock`.
    ///
    /// An opaque sheet yields its empty placeholder, so that loops over all
    /// sheets find nothing in it. Operations on a named sheet reject opaque
    /// sheets in [`Self::sheet_index`] instead.
    pub(crate) fn worksheet_ref_by_index(&self, idx: usize) -> Result<&WorksheetXml> {
        if let Some(ws) = self.worksheets[idx].1.get() {
            return Ok(ws);
        }
        if !self.sheet_included.get(idx).copied().unwrap_or(true) {
            return Ok(self.worksheets[idx].1.get_or_init(WorksheetXml::default));
        }
        let ws = self.parse_sheet_source(idx, self.read_row_limit(idx))?;
        Ok(self.worksheets[idx].1.get_or_init(|| ws))
    }

    /// Parse the sheet at `idx` from its retained bytes or its package part,
    /// at most `row_limit` rows of it.
    fn parse_sheet_source(&self, idx: usize, row_limit: Option<u32>) -> Result<WorksheetXml> {
        if let Some(Some(bytes)) = self.raw_sheet_xml.get(idx) {
            return io::deserialize_worksheet_xml_with_row_limit(
                std::io::Cursor::new(bytes.as_slice()),
                row_limit,
                &self.limits.open,
                self.limits.event_buffer,
            );
        }
        if self.has_package_source(idx) {
            return self.deserialize_package_sheet(idx, row_limit);
        }
        Err(Error::Internal(format!(
            "sheet at index {idx} has no materialized or deferred data"
        )))
    }

    /// Whether the package holds the original part of the sheet at `idx`.
    fn has_package_source(&self, idx: usize) -> bool {
        self.package_source.is_some()
            && self.sheet_package_backed.get(idx).copied().unwrap_or(false)
    }

    /// Public immutable reference to a worksheet's XML by sheet name.
    /// Deferred sheets are hydrated lazily on first access.
    pub fn worksheet_xml_ref(&self, sheet: &str) -> Result<&WorksheetXml> {
        self.worksheet_ref(sheet)
    }

    /// Public immutable reference to the shared string table.
    pub fn sst_ref(&self) -> &SharedStringTable {
        &self.sst_runtime
    }

    /// Rebuild the sheet name -> index lookup after any structural change
    /// to the worksheets vector.
    pub(crate) fn rebuild_sheet_index(&mut self) {
        debug_assert!(
            self.sheet_paths_match_relationships(),
            "sheet_paths or sheet_kinds desync"
        );
        self.sheet_name_index.clear();
        self.array_ranges.clear();
        self.shared_formulas
            .get_mut()
            .unwrap_or_else(PoisonError::into_inner)
            .clear();
        for (i, (name, _ws_lock)) in self.worksheets.iter().enumerate() {
            self.sheet_name_index.insert(name.clone(), i);
        }
    }

    /// Whether the cached sheet paths and kinds equal a fresh resolution of
    /// the workbook relationships.
    fn sheet_paths_match_relationships(&self) -> bool {
        let resolved = sheet_relationships(&self.workbook_xml, &self.workbook_rels);
        self.sheet_paths.len() == resolved.len()
            && self.sheet_kinds.len() == resolved.len()
            && resolved.iter().enumerate().all(|(idx, sheet)| {
                sheet.is_some_and(|(relationship, kind)| {
                    self.sheet_kinds[idx] == kind
                        && self.sheet_paths[idx]
                            == resolve_relationship_target("xl/workbook.xml", &relationship.target)
                })
            })
    }

    /// Load the complete sheet at the given index for an operation that may
    /// change it. This is used by `&mut self` methods that need a mutable
    /// `OnceLock` reference via `get_mut()`, which requires the lock to be
    /// initialized. The empty placeholder of an opaque sheet stays as it is.
    ///
    /// A worksheet that was read with the `sheet_rows` limit is replaced by all
    /// of its rows, because a save would otherwise drop the rest. So is the
    /// placeholder of a sheet that `OpenOptions::sheets` left out.
    fn ensure_hydrated(&mut self, idx: usize) -> Result<()> {
        if self.sheet_kind(idx) != SheetKind::Worksheet {
            return Ok(());
        }
        // Every cell edit comes here.
        if self.is_materialized(idx) {
            return Ok(());
        }
        match self.unread_sheet(idx)? {
            Some(ws) => self.hold_complete_sheet(idx, ws),
            None => self.sheet_materialized[idx] = true,
        }
        Ok(())
    }

    /// The sheet at `idx` with all of its rows, or `None` when its model has them
    /// already. An operation that can still fail reads this and keeps it with
    /// [`Self::hold_complete_sheet`] once it succeeds.
    fn unread_sheet(&self, idx: usize) -> Result<Option<WorksheetXml>> {
        if self.is_materialized(idx) {
            return Ok(None);
        }
        if self.worksheets[idx].1.get().is_some() {
            let has_source = matches!(self.raw_sheet_xml.get(idx), Some(Some(_)))
                || self.has_package_source(idx);
            let is_placeholder = !self.sheet_included.get(idx).copied().unwrap_or(true);
            if !has_source || !(is_placeholder || self.holds_limited_rows(idx)) {
                return Ok(None);
            }
        }
        self.parse_sheet_source(idx, None).map(Some)
    }

    /// Whether the model of the sheet at `idx` is known to have all of its rows.
    fn is_materialized(&self, idx: usize) -> bool {
        self.worksheets[idx].1.get().is_some()
            && self.sheet_materialized.get(idx).copied().unwrap_or(true)
    }

    /// Keep `ws`, which has all rows of the sheet at `idx`, as its model.
    fn hold_complete_sheet(&mut self, idx: usize, ws: WorksheetXml) {
        self.forget_shared_formulas(idx);
        self.array_ranges.forget(idx);
        self.worksheet_rels.forget_links(idx);
        self.worksheets[idx].1 = initialized_lock(ws);
        self.sheet_materialized[idx] = true;
    }

    /// Hydrate if needed and return a mutable reference to the worksheet
    /// at the given index. Callers must hold `&mut self`.
    pub(crate) fn worksheet_mut_by_index(&mut self, idx: usize) -> Result<&mut WorksheetXml> {
        self.forget_shared_formulas(idx);
        self.worksheet_mut_keeping_groups(idx)
    }

    /// [`Self::worksheet_mut_by_index`] for an edit as in
    /// [`Self::mark_sheet_dirty_keeping_groups`].
    fn worksheet_mut_keeping_groups(&mut self, idx: usize) -> Result<&mut WorksheetXml> {
        self.reject_opaque_sheet(idx)?;
        self.reject_streamed_mutation(idx)?;
        self.ensure_hydrated(idx)?;
        self.mark_sheet_dirty_keeping_groups(idx);
        Ok(self.worksheets[idx].1.get_mut().unwrap())
    }

    /// Parse at most `row_limit` rows of a worksheet from the package. An
    /// opaque sheet yields an empty worksheet without reading its part.
    fn deserialize_package_sheet(
        &self,
        idx: usize,
        row_limit: Option<u32>,
    ) -> Result<WorksheetXml> {
        if self.sheet_kind(idx) != SheetKind::Worksheet {
            return Ok(WorksheetXml::default());
        }
        let source = self.package_source.as_ref().ok_or_else(|| {
            Error::Internal(format!("sheet at index {idx} has no package source"))
        })?;
        let limits = &self.limits;
        let worksheet = source.parse_xml_part(
            &self.sheet_part_path(idx),
            &limits.open,
            limits.event_buffer,
            |reader| {
                io::deserialize_worksheet_xml_with_row_limit(
                    reader,
                    row_limit,
                    &limits.open,
                    limits.event_buffer,
                )
            },
        )?;
        io::validate_materialized_worksheet_table_parts(
            &worksheet,
            self.worksheet_rels.get(&idx),
            &self.sheet_part_path(idx),
        )?;
        Ok(worksheet)
    }

    /// Parse a complete worksheet from the package in order to write it
    /// again. Fails for an opaque sheet, which must be copied instead.
    fn deserialize_package_sheet_for_save(&self, idx: usize) -> Result<WorksheetXml> {
        self.reject_opaque_sheet(idx)?;
        self.deserialize_package_sheet(idx, None)
    }

    /// Package path of the sheet part at `sheet_idx`. Falls back to the
    /// default `xl/worksheets/sheet{N}.xml` naming for an unknown index.
    pub(crate) fn sheet_part_path(&self, sheet_idx: usize) -> String {
        self.sheet_paths
            .get(sheet_idx)
            .cloned()
            .unwrap_or_else(|| format!("xl/worksheets/sheet{}.xml", sheet_idx + 1))
    }

    /// The typed worksheet at `idx` when it holds the sheet's content. `None`
    /// for a sheet that was not parsed yet and for the empty placeholder of a
    /// sheet that `OpenOptions::sheets` left out.
    fn loaded_worksheet(&self, idx: usize) -> Option<&WorksheetXml> {
        let flag = |flags: &[bool]| flags.get(idx).copied().unwrap_or(true);
        let worksheet = self.worksheets.get(idx)?.1.get()?;
        (flag(&self.sheet_included) || flag(&self.sheet_materialized)).then_some(worksheet)
    }

    /// The `extLst` element of a package-backed worksheet as written in its
    /// part, without parsing the sheet.
    fn source_extension_list(&self, idx: usize) -> Result<Option<Vec<u8>>> {
        let Some(spool) = self.spool_source_sheet(idx)? else {
            return Ok(None);
        };
        source::extract_worksheet_extension_fragment(std::io::BufReader::new(spool))
    }

    /// The decompressed part of a package-backed sheet; `None` for a sheet
    /// that was created after open.
    fn spool_source_sheet(&self, idx: usize) -> Result<Option<std::fs::File>> {
        #[cfg(test)]
        SPOOLED_SHEETS.with(|sheets| sheets.set(sheets.get() + 1));
        let is_package_backed = self.sheet_package_backed.get(idx).copied();
        match &self.package_source {
            Some(source) if is_package_backed.unwrap_or(false) => source
                .spool_xml_part(&self.sheet_part_path(idx), &self.limits.open)
                .map(Some),
            _ => Ok(None),
        }
    }

    /// Path of the VML part that draws the notes and form controls of a sheet:
    /// the one its `legacyDrawing` element names. A header or footer image has
    /// a VML part of its own, which must not be mistaken for it.
    pub(crate) fn note_vml_path(&self, sheet_idx: usize) -> Option<String> {
        let relationships = &self.worksheet_rels.get(&sheet_idx)?.relationships;
        let sheet_path = self.sheet_part_path(sheet_idx);
        let resolve = |relationship: &Relationship| {
            resolve_relationship_target(&sheet_path, &relationship.target)
        };
        let drawings: Vec<&Relationship> = relationships
            .iter()
            .filter(|relationship| relationship.rel_type == rel_types::VML_DRAWING)
            .collect();
        let [first, others @ ..] = drawings.as_slice() else {
            return None;
        };
        if others.is_empty() && has_note_relationship(relationships) {
            return Some(resolve(first));
        }
        let id = match self.loaded_worksheet(sheet_idx) {
            Some(worksheet) => worksheet
                .legacy_drawing
                .as_ref()
                .map(|drawing| drawing.r_id.clone()),
            None if !self.has_package_source(sheet_idx) => None,
            // An unreadable sheet names nothing; opening it reports the error.
            None => self
                .deferred_parts
                .legacy_drawing_id(sheet_path.clone(), || {
                    let spool = self.spool_source_sheet(sheet_idx).ok().flatten()?;
                    source::find_legacy_drawing_id(std::io::BufReader::new(spool)).ok()?
                }),
        }?;
        drawings
            .into_iter()
            .find(|relationship| relationship.id == id)
            .map(resolve)
    }

    fn owned_drawing_path(&self, sheet_idx: usize) -> Option<String> {
        let sheet_path = self.sheet_part_path(sheet_idx);
        self.worksheet_rels
            .get(&sheet_idx)?
            .relationships
            .iter()
            .find(|relationship| relationship.rel_type == rel_types::DRAWING)
            .map(|relationship| resolve_relationship_target(&sheet_path, &relationship.target))
    }

    /// Fail before any mutation when the sheet is opaque or its drawing
    /// cannot be parsed.
    fn ensure_owned_drawing_hydratable(&self, sheet_idx: usize) -> Result<()> {
        self.reject_opaque_sheet(sheet_idx)?;
        let _scope = self.aux_parse_scope();
        let Some(owned_path) = self.owned_drawing_path(sheet_idx) else {
            return Ok(());
        };
        if self
            .worksheet_drawings
            .get(&sheet_idx)
            .and_then(|drawing_idx| self.drawings.get(*drawing_idx))
            .is_some_and(|(path, _)| *path == owned_path)
        {
            return Ok(());
        }
        if let Some(bytes) = self
            .deferred_parts
            .get_path(aux::AuxCategory::Drawings, &owned_path)
        {
            return drawing_doc::DrawingIndex::scan(&owned_path, bytes)
                .map(|_| ())
                .map_err(|_| {
                    io::budget_error_or(Error::InvalidArgument(format!(
                        "cannot modify worksheet drawing '{owned_path}' because it is not parsed"
                    )))
                });
        }
        Err(Error::InvalidArgument(format!(
            "cannot modify worksheet drawing '{owned_path}' because it is not parsed"
        )))
    }

    fn ensure_drawing_relationships_hydratable(&self, sheet_idx: usize) -> Result<()> {
        let _scope = self.aux_parse_scope();
        self.ensure_owned_drawing_hydratable(sheet_idx)?;
        let Some(drawing_path) = self.owned_drawing_path(sheet_idx) else {
            return Ok(());
        };
        let rels_path = relationship_part_path(&drawing_path);
        if self
            .worksheet_drawings
            .get(&sheet_idx)
            .is_some_and(|drawing_idx| self.drawing_rels.contains_key(drawing_idx))
        {
            return Ok(());
        }
        if let Some(bytes) = self
            .deferred_parts
            .get_path(aux::AuxCategory::DrawingRels, &rels_path)
        {
            return io::xml_from_reader::<_, Relationships>(bytes)
                .map(|_| ())
                .map_err(|_| {
                    io::budget_error_or(Error::InvalidArgument(format!(
                        "cannot modify drawing relationships '{rels_path}' because they are not parsed"
                    )))
                });
        }
        if self.clean_raw_graph_part(&rels_path).is_some() {
            return Err(Error::InvalidArgument(format!(
                "cannot modify drawing relationships '{rels_path}' because they are not parsed"
            )));
        }
        Ok(())
    }

    pub(crate) fn ensure_owned_drawing_parsed(&self, sheet_idx: usize) -> Result<Option<usize>> {
        let Some(owned_path) = self.owned_drawing_path(sheet_idx) else {
            return Ok(None);
        };
        let drawing_idx = self
            .worksheet_drawings
            .get(&sheet_idx)
            .copied()
            .filter(|drawing_idx| {
                self.drawings
                    .get(*drawing_idx)
                    .is_some_and(|(path, _)| *path == owned_path)
            })
            .ok_or_else(|| {
                Error::InvalidArgument(format!(
                    "cannot modify worksheet drawing '{owned_path}' because it is not parsed"
                ))
            })?;
        Ok(Some(drawing_idx))
    }

    pub(crate) fn ensure_drawing_relationships_editable(
        &self,
        sheet_idx: usize,
    ) -> Result<Option<usize>> {
        let Some(drawing_idx) = self.ensure_owned_drawing_parsed(sheet_idx)? else {
            return Ok(None);
        };
        let drawing_path = &self.drawings[drawing_idx].0;
        let rels_path = relationship_part_path(drawing_path);
        if self.clean_raw_graph_part(&rels_path).is_some()
            && !self.drawing_rels.contains_key(&drawing_idx)
        {
            return Err(Error::InvalidArgument(format!(
                "cannot modify drawing relationships '{rels_path}' because they are not parsed"
            )));
        }
        Ok(Some(drawing_idx))
    }

    /// Create a forward-only streaming reader for the named sheet.
    ///
    /// The reader processes worksheet XML row-by-row without materializing the
    /// full DOM, enabling bounded-memory processing of large worksheets. The
    /// workbook's shared string table is passed through to the reader, and so is
    /// the `sheet_rows` limit until the sheet is changed.
    ///
    /// Clean package-backed sheets are decompressed into an anonymous spool;
    /// dirty sheets are serialized directly into one. Neither path allocates a
    /// second sheet-sized byte vector.
    pub fn open_sheet_reader(
        &self,
        sheet: &str,
    ) -> Result<
        crate::stream_reader::SheetStreamReader<'_, crate::stream_reader::SheetReaderInput<'_>>,
    > {
        let idx = self.sheet_index(sheet)?;
        let input = self.sheet_reader_input(idx)?;
        Ok(
            crate::stream_reader::SheetStreamReader::new(input, &self.sst_runtime)
                .row_limit(self.read_row_limit(idx))
                .date_promotion(self.date_interpretation, self.computed_style_is_date())
                .date_system(self.date_system()),
        )
    }

    /// Create an owned forward-only streaming reader for the named sheet.
    ///
    /// Unlike [`Self::open_sheet_reader`], the returned reader owns a disk-backed
    /// source and an O(1) copy-on-write shared-string snapshot, so it has no
    /// lifetime tied to the workbook. This is suitable for FFI contexts.
    pub fn open_sheet_reader_owned(
        &self,
        sheet: &str,
    ) -> Result<crate::stream_reader::OwnedSheetStreamReader> {
        let idx = self.sheet_index(sheet)?;
        let spool = self.sheet_reader_spool(idx)?;
        let sst_snapshot = self.sst_runtime.clone_for_read();
        Ok(
            crate::stream_reader::OwnedSheetStreamReader::from_spool(spool, sst_snapshot)
                .row_limit(self.read_row_limit(idx))
                .date_promotion(self.date_interpretation, self.computed_style_is_date())
                .date_system(self.date_system()),
        )
    }

    /// Precompute, for each cellXf, whether its number format is a date
    /// format. Used by streaming readers to decide whether to promote
    /// `t="n"` cells to `CellValue::Date` under
    /// [`DateInterpretation::NumFmt`].
    ///
    /// Returns an empty vector when the [`DateInterpretation::CellType`]
    /// mode is active; stream readers short-circuit on interpretation
    /// alone before consulting the lookup, so the empty allocation is a
    /// cheap default and the lookup work is skipped entirely.
    fn computed_style_is_date(&self) -> Vec<bool> {
        if matches!(self.date_interpretation, DateInterpretation::CellType) {
            return Vec::new();
        }
        crate::style::compute_style_is_date(&self.stylesheet)
    }

    /// Date-style lookup for read-only transfer encoders.
    #[doc(hidden)]
    pub fn transfer_date_style_lookup(&self) -> Vec<bool> {
        self.computed_style_is_date()
    }

    fn sheet_reader_input(&self, idx: usize) -> Result<crate::stream_reader::SheetReaderInput<'_>> {
        let dirty = self.sheet_dirty.get(idx).copied().unwrap_or(true);
        let included = self.sheet_included.get(idx).copied().unwrap_or(true);
        if included && !dirty {
            if let Some(Some(bytes)) = self.raw_sheet_xml.get(idx) {
                return Ok(crate::stream_reader::SheetReaderInput::Borrowed(
                    std::io::Cursor::new(bytes.as_slice()),
                ));
            }
            if self.sheet_package_backed.get(idx).copied().unwrap_or(false) {
                if let Some(source) = &self.package_source {
                    let spool =
                        source.spool_xml_part(&self.sheet_part_path(idx), &self.limits.open)?;
                    return Ok(crate::stream_reader::SheetReaderInput::Spool(
                        std::io::BufReader::new(spool),
                    ));
                }
            }
        }

        Ok(crate::stream_reader::SheetReaderInput::Spool(
            std::io::BufReader::new(spool_worksheet_xml(
                self.worksheet_ref_by_index(idx)?,
                self.worksheet_spool_limit(),
            )?),
        ))
    }

    fn sheet_reader_spool(&self, idx: usize) -> Result<std::fs::File> {
        let dirty = self.sheet_dirty.get(idx).copied().unwrap_or(true);
        let included = self.sheet_included.get(idx).copied().unwrap_or(true);
        if included && !dirty {
            if let Some(Some(bytes)) = self.raw_sheet_xml.get(idx) {
                use std::io::{Seek as _, Write as _};
                let mut spool = tempfile::tempfile()?;
                spool.write_all(bytes)?;
                spool.seek(std::io::SeekFrom::Start(0))?;
                return Ok(spool);
            }
            if self.sheet_package_backed.get(idx).copied().unwrap_or(false) {
                if let Some(source) = &self.package_source {
                    return source.spool_xml_part(&self.sheet_part_path(idx), &self.limits.open);
                }
            }
        }
        spool_worksheet_xml(
            self.worksheet_ref_by_index(idx)?,
            self.worksheet_spool_limit(),
        )
    }
}
