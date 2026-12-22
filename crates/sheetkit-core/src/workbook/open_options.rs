/// Controls how worksheets and auxiliary parts are parsed during open.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum ReadMode {
    /// Parse all parts eagerly. Equivalent to the old `Full` mode.
    Eager,
    /// Skip auxiliary parts (comments, drawings, charts, images, doc props,
    /// pivot tables, slicers, threaded comments, VBA, tables, form controls).
    /// These are stored as raw bytes for on-demand parsing or direct
    /// round-trip preservation. Equivalent to the old `ReadFast` mode.
    /// Will evolve into true lazy on-demand hydration in later workstreams.
    /// This is the default mode.
    #[default]
    Lazy,
    /// Forward-only streaming read mode (reserved for future use).
    /// Currently behaves the same as `Lazy`.
    Stream,
}

/// Controls when auxiliary parts (comments, charts, images, etc.) are parsed.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum AuxParts {
    /// Parse auxiliary parts only when accessed. This is the default.
    #[default]
    Deferred,
    /// Parse all auxiliary parts during open.
    EagerLoad,
}

/// Controls how number cells carrying a date-like number format are
/// returned.
///
/// OOXML distinguishes between a cell's value type (`t="n"`, `t="d"`, ...)
/// and the number format applied to it. Microsoft Excel itself almost
/// never emits `t="d"`; dates are instead stored as `t="n"` with a date
/// number format attached. Depending on the caller's needs, sheetkit can
/// either honor the `t` attribute literally or promote such number cells
/// to [`CellValue::Date`](crate::cell::CellValue::Date).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum DateInterpretation {
    /// Follow the cell's `t` attribute strictly. A `t="n"` cell is
    /// returned as `CellValue::Number` even when its number format is a
    /// date format; only `t="d"` cells become `CellValue::Date`. Matches
    /// the OOXML spec literally. Opt in when you want to treat the raw
    /// cell type as the source of truth.
    CellType,
    /// Promote `t="n"` (or untyped) cells whose style references a
    /// built-in date number format (IDs 14-22, 45-47) or a custom format
    /// code containing date/time tokens (y, m, d, h, s) to
    /// `CellValue::Date`. This is the default, and matches how Microsoft
    /// Excel stores dates in practice.
    #[default]
    NumFmt,
}

/// Options for controlling how a workbook is opened and parsed.
///
/// Resource dimensions use finite secure defaults. Read mode defaults to
/// `Lazy` and auxiliary parts default to `Deferred`.
/// Use the builder-style setter methods for convenience.
#[derive(Debug, Clone, Default)]
pub struct OpenOptions {
    /// Maximum number of rows to read per sheet. Reads do not see the rows
    /// beyond this limit.
    ///
    /// The first operation that can change a sheet loads all of it, so that a
    /// save keeps every row; later reads of that sheet see every row too.
    pub sheet_rows: Option<u32>,

    /// Only parse sheets whose names are in this list. Sheets not listed
    /// are represented as empty worksheets (their XML is not parsed).
    /// `None` means parse all sheets.
    pub sheets: Option<Vec<String>>,

    /// Maximum total decompressed size of all ZIP entries in bytes.
    /// Compatibility override for aggregate declared and actual ZIP bytes.
    /// `None` uses the finite values in [`OpenLimits`](super::OpenLimits).
    pub max_unzip_size: Option<u64>,

    /// Maximum number of ZIP entries allowed.
    /// Compatibility override for archive entry count.
    /// `None` uses the finite value in [`OpenLimits`](super::OpenLimits).
    pub max_zip_entries: Option<usize>,

    /// Independently configurable finite resource limits.
    pub limits: super::OpenLimits,

    /// Independently configurable finite encryption-container and KDF limits.
    #[cfg(feature = "encryption")]
    pub crypt_limits: crate::crypt::CryptLimits,

    /// Reject encrypted files that use Standard Encryption, which has no
    /// integrity check, so that only authenticated (Agile) encryption opens.
    /// Defaults to `false`, which accepts both schemes. The rejection is an
    /// [`Error::UnsupportedEncryption`](crate::error::Error::UnsupportedEncryption)
    /// returned before any password derivation.
    #[cfg(feature = "encryption")]
    pub require_authenticated_encryption: bool,

    /// Independently configurable finite VBA project limits.
    pub vba_limits: crate::vba::VbaLimits,

    /// Read mode: `Lazy` (default) skips auxiliary parts for faster
    /// read-only workloads; `Eager` parses everything; `Stream` is
    /// reserved for future streaming reads.
    pub read_mode: ReadMode,

    /// Controls when auxiliary parts are parsed.
    pub aux_parts: AuxParts,

    /// Controls how date-formatted number cells are returned. Defaults to
    /// [`DateInterpretation::NumFmt`], which matches how Excel authors
    /// files in practice. Use [`DateInterpretation::CellType`] when you
    /// want spec-literal behavior.
    pub date_interpretation: DateInterpretation,

    /// Trust level of the opened workbook. Defaults to
    /// [`Trust::Untrusted`](crate::trust::Trust::Untrusted), which keeps the
    /// finite default limits. [`Trust::Trusted`](crate::trust::Trust::Trusted)
    /// lifts SheetKit's quantity limits; any limit field set to a value other
    /// than its untrusted default, `max_unzip_size`, and `max_zip_entries`
    /// still apply as given.
    pub trust: crate::trust::Trust,
}

impl OpenOptions {
    /// Create options with finite secure limits, lazy read, and deferred parts.
    pub fn new() -> Self {
        Self::default()
    }

    /// Set the maximum number of rows to read per sheet.
    pub fn sheet_rows(mut self, rows: u32) -> Self {
        self.sheet_rows = Some(rows);
        self
    }

    /// Only parse sheets whose names are in this list.
    pub fn sheets(mut self, names: Vec<String>) -> Self {
        self.sheets = Some(names);
        self
    }

    /// Set the maximum total decompressed size in bytes.
    pub fn max_unzip_size(mut self, size: u64) -> Self {
        self.max_unzip_size = Some(size);
        self
    }

    /// Set the maximum number of ZIP entries.
    pub fn max_zip_entries(mut self, count: usize) -> Self {
        self.max_zip_entries = Some(count);
        self
    }

    /// Override the outer input byte limit for this open operation.
    pub fn max_outer_input_bytes(mut self, bytes: u64) -> Self {
        self.limits.outer_input_bytes = bytes;
        self
    }

    /// Override the declared byte limit for each archive entry.
    pub fn max_entry_declared_bytes(mut self, bytes: u64) -> Self {
        self.limits.entry_declared_bytes = bytes;
        self
    }

    /// Override the actual byte limit for each archive entry.
    pub fn max_entry_actual_bytes(mut self, bytes: u64) -> Self {
        self.limits.entry_actual_bytes = bytes;
        self
    }

    /// Override the aggregate declared archive byte limit.
    pub fn max_aggregate_declared_bytes(mut self, bytes: u64) -> Self {
        self.limits.aggregate_declared_bytes = bytes;
        self
    }

    /// Override the aggregate actual archive byte limit.
    pub fn max_aggregate_actual_bytes(mut self, bytes: u64) -> Self {
        self.limits.aggregate_actual_bytes = bytes;
        self
    }

    /// Override the per-entry expansion ratio limit.
    pub fn max_compression_ratio(mut self, ratio: u64) -> Self {
        self.limits.compression_ratio = ratio;
        self
    }

    /// Override the decompressed entry size at or below which the expansion
    /// ratio is not enforced. `0` enforces the ratio for every entry.
    pub fn compression_ratio_floor_bytes(mut self, bytes: u64) -> Self {
        self.limits.compression_ratio_floor_bytes = bytes;
        self
    }

    /// Override the actual byte limit for each XML part.
    pub fn max_xml_part_bytes(mut self, bytes: u64) -> Self {
        self.limits.xml_bytes = bytes;
        self
    }

    /// Override the byte limit for raw package data retained after open.
    pub fn max_retained_package_bytes(mut self, bytes: u64) -> Self {
        self.limits.retained_package_bytes = bytes;
        self
    }

    /// Override the byte limit for the fixed-size memory of typed XML list
    /// elements created during one open or one lazy sheet hydration. See
    /// [`OpenLimits::parsed_element_bytes`](super::OpenLimits::parsed_element_bytes).
    /// The value must be between 1 and 4 GiB; others fail the open with a
    /// validation resource limit error.
    pub fn max_parsed_element_bytes(mut self, bytes: u64) -> Self {
        self.limits.parsed_element_bytes = bytes;
        self
    }

    /// Override encryption-container and password-derivation limits.
    #[cfg(feature = "encryption")]
    pub fn crypt_limits(mut self, limits: crate::crypt::CryptLimits) -> Self {
        self.crypt_limits = limits;
        self
    }

    /// Require authenticated encryption: reject Standard Encryption, which
    /// has no integrity check. See the `require_authenticated_encryption`
    /// field.
    #[cfg(feature = "encryption")]
    pub fn require_authenticated_encryption(mut self, required: bool) -> Self {
        self.require_authenticated_encryption = required;
        self
    }

    /// Override VBA project parsing limits.
    pub fn vba_limits(mut self, limits: crate::vba::VbaLimits) -> Self {
        self.vba_limits = limits;
        self
    }

    /// Set the trust level of the opened workbook. See the `trust` field.
    pub fn trust(mut self, trust: crate::trust::Trust) -> Self {
        self.trust = trust;
        self
    }

    /// Set the read mode. `Lazy` skips auxiliary parts for faster
    /// read-only workloads. `Stream` is reserved for future use.
    pub fn read_mode(mut self, mode: ReadMode) -> Self {
        self.read_mode = mode;
        self
    }

    /// Set the auxiliary parts parsing policy.
    pub fn aux_parts(mut self, policy: AuxParts) -> Self {
        self.aux_parts = policy;
        self
    }

    /// Set the date interpretation policy. When set to
    /// [`DateInterpretation::NumFmt`], number cells that carry a date
    /// number format are returned as `CellValue::Date` instead of
    /// `CellValue::Number`.
    pub fn date_interpretation(mut self, interpretation: DateInterpretation) -> Self {
        self.date_interpretation = interpretation;
        self
    }

    /// Returns true when auxiliary parts should be skipped during open.
    /// Lazy/Stream modes always skip. Eager mode respects `aux_parts`.
    pub(crate) fn skip_aux_parts(&self) -> bool {
        match self.read_mode {
            ReadMode::Eager => self.aux_parts == AuxParts::Deferred,
            ReadMode::Lazy | ReadMode::Stream => true,
        }
    }

    /// Returns true when worksheets are parsed during open (`Eager` mode).
    pub(crate) fn is_eager(&self) -> bool {
        self.read_mode == ReadMode::Eager
    }

    /// Check whether a given sheet name should be parsed based on the `sheets` filter.
    pub(crate) fn should_parse_sheet(&self, name: &str) -> bool {
        match &self.sheets {
            None => true,
            Some(names) => names.iter().any(|n| n == name),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_default_options() {
        let opts = OpenOptions::default();
        assert!(opts.sheet_rows.is_none());
        assert!(opts.sheets.is_none());
        assert!(opts.max_unzip_size.is_none());
        assert!(opts.max_zip_entries.is_none());
        assert_eq!(opts.limits, crate::workbook::OpenLimits::default());
        assert_eq!(opts.read_mode, ReadMode::Lazy);
        assert!(opts.skip_aux_parts());
        assert_eq!(opts.date_interpretation, DateInterpretation::NumFmt);
        assert_eq!(opts.trust, crate::trust::Trust::Untrusted);
    }

    #[test]
    fn test_date_interpretation_default_is_num_fmt() {
        assert_eq!(DateInterpretation::default(), DateInterpretation::NumFmt);
    }

    #[test]
    fn test_date_interpretation_builder() {
        let opts = OpenOptions::new().date_interpretation(DateInterpretation::CellType);
        assert_eq!(opts.date_interpretation, DateInterpretation::CellType);

        let opts = opts.date_interpretation(DateInterpretation::NumFmt);
        assert_eq!(opts.date_interpretation, DateInterpretation::NumFmt);
    }

    #[test]
    fn test_builder_methods() {
        let opts = OpenOptions::new()
            .sheet_rows(100)
            .sheets(vec!["Sheet1".to_string()])
            .max_unzip_size(1_000_000)
            .max_zip_entries(500);
        assert_eq!(opts.sheet_rows, Some(100));
        assert_eq!(opts.sheets, Some(vec!["Sheet1".to_string()]));
        assert_eq!(opts.max_unzip_size, Some(1_000_000));
        assert_eq!(opts.max_zip_entries, Some(500));
    }

    #[test]
    fn test_read_mode_builder() {
        let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
        assert_eq!(opts.read_mode, ReadMode::Lazy);
        assert!(opts.skip_aux_parts());
    }

    #[test]
    fn test_read_mode_default_is_lazy() {
        let mode = ReadMode::default();
        assert_eq!(mode, ReadMode::Lazy);
    }

    #[test]
    fn test_read_mode_combined_with_other_options() {
        let opts = OpenOptions::new().sheet_rows(50).read_mode(ReadMode::Lazy);
        assert_eq!(opts.sheet_rows, Some(50));
        assert!(opts.skip_aux_parts());
    }

    #[test]
    fn test_stream_mode_skips_aux_parts() {
        let opts = OpenOptions::new().read_mode(ReadMode::Stream);
        assert!(opts.skip_aux_parts());
        assert!(!opts.is_eager());
    }

    #[test]
    fn test_aux_parts_default_is_deferred() {
        let opts = OpenOptions::default();
        assert_eq!(opts.aux_parts, AuxParts::Deferred);
    }

    #[test]
    fn test_aux_parts_deferred() {
        let opts = OpenOptions::new().aux_parts(AuxParts::Deferred);
        assert_eq!(opts.aux_parts, AuxParts::Deferred);
    }

    #[test]
    fn test_eager_mode_with_deferred_aux_skips_aux() {
        let opts = OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .aux_parts(AuxParts::Deferred);
        assert!(opts.skip_aux_parts());
    }

    #[test]
    fn test_eager_mode_with_eager_aux_parses_all() {
        let opts = OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .aux_parts(AuxParts::EagerLoad);
        assert!(!opts.skip_aux_parts());
    }

    #[test]
    fn test_should_parse_sheet_no_filter() {
        let opts = OpenOptions::default();
        assert!(opts.should_parse_sheet("Sheet1"));
        assert!(opts.should_parse_sheet("anything"));
    }

    #[test]
    fn test_should_parse_sheet_with_filter() {
        let opts = OpenOptions::new().sheets(vec!["Sales".to_string(), "Data".to_string()]);
        assert!(opts.should_parse_sheet("Sales"));
        assert!(opts.should_parse_sheet("Data"));
        assert!(!opts.should_parse_sheet("Sheet1"));
        assert!(!opts.should_parse_sheet("Other"));
    }

    #[test]
    fn test_helper_methods() {
        let eager = OpenOptions::new().read_mode(ReadMode::Eager);
        assert!(eager.is_eager());

        let lazy = OpenOptions::new().read_mode(ReadMode::Lazy);
        assert!(!lazy.is_eager());

        let stream = OpenOptions::new().read_mode(ReadMode::Stream);
        assert!(!stream.is_eager());
    }
}
