//! Trust levels and the limit profiles they select.
//!
//! A workbook carries a [`Trust`] level. Untrusted workbooks (the default for
//! opened files) keep SheetKit's finite quantity limits; trusted workbooks
//! (the default for [`Workbook::new`](crate::workbook::Workbook::new)) keep
//! only Excel specification limits, structural and safety checks, stack
//! bounds, and limits the caller set explicitly.

use std::num::NonZeroUsize;
use std::str::FromStr;

#[cfg(feature = "encryption")]
use crate::crypt::CryptLimits;
use crate::error::{Error, Result};
use crate::formula::FormulaLimits;
use crate::resource::{ResourceCategory, ResourceDimension, ResourceOperation};
use crate::save::{SaveLimits, StreamLimits};
use crate::traversal::TraversalLimits;
use crate::vba::VbaLimits;
use crate::workbook::{OpenLimits, OpenOptions};

/// How far SheetKit trusts the source of a workbook.
///
/// Untrusted workbooks are bounded by SheetKit's finite quantity limits.
/// Trusted workbooks keep only Excel specification limits, structural and
/// safety checks, and explicitly requested limits; memory and time are
/// then bounded only by the system.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, PartialOrd, Ord, Default)]
#[non_exhaustive]
pub enum Trust {
    /// Default for opened files.
    #[default]
    Untrusted,
    /// Default for `Workbook::new()`; opt in for files from trusted sources.
    Trusted,
}

impl Trust {
    /// Returns `"untrusted"` or `"trusted"`.
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Untrusted => "untrusted",
            Self::Trusted => "trusted",
        }
    }
}

impl std::fmt::Display for Trust {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str(self.as_str())
    }
}

impl FromStr for Trust {
    type Err = Error;

    /// Parses exactly `"trusted"` or `"untrusted"`; anything else returns
    /// [`Error::InvalidArgument`].
    fn from_str(value: &str) -> Result<Self> {
        match value {
            "untrusted" => Ok(Self::Untrusted),
            "trusted" => Ok(Self::Trusted),
            _ => Err(Error::InvalidArgument(
                "trust must be trusted or untrusted".to_string(),
            )),
        }
    }
}

/// A limit that Trusted lifts: no finite bound.
pub(crate) const UNLIMITED: u64 = u64::MAX;

/// Suffix appended to errors whose limit is an untrusted default that
/// Trusted lifts.
pub(crate) const TRUST_HINT_SUFFIX: &str = "; this is the default limit for untrusted workbooks: if the file comes from a trusted source, open it as trusted";

/// Error returned when a workbook's trust would be lowered.
const TRUST_LOWERING_ERROR: &str = "workbook trust cannot be lowered from trusted to untrusted";

const MIB: u64 = 1024 * 1024;

/// Skipped-event budget of the serde XML reader for untrusted workbooks.
const UNTRUSTED_XML_EVENT_BUFFER: NonZeroUsize =
    sheetkit_xml::element_budget::DEFAULT_EVENT_BUFFER_LIMIT;

/// Ceiling for an explicit value under `trust`.
pub(crate) const fn explicit_ceiling(trust: Trust, untrusted: u64, trusted: u64) -> u64 {
    match trust {
        Trust::Untrusted => untrusted,
        Trust::Trusted => trusted,
    }
}

/// Checks that `value` lies in `1..=ceiling` for `trust`. On violation
/// returns the `(limit, observed)` pair to report: zero reports the
/// untrusted ceiling in both modes, as validation always has.
pub(crate) const fn bound_violation(
    trust: Trust,
    value: u64,
    untrusted: u64,
    trusted: u64,
) -> Option<(u64, u64)> {
    let ceiling = explicit_ceiling(trust, untrusted, trusted);
    if value != 0 && value <= ceiling {
        return None;
    }
    let limit = if value == 0 { untrusted } else { ceiling };
    let floor = limit.saturating_add(1);
    Some((limit, if value > floor { value } else { floor }))
}

/// What the caller asked for at open, kept so trust can be raised later.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub(crate) struct LimitRequest {
    /// `OpenOptions::limits` as given.
    pub open: OpenLimits,
    /// `OpenOptions::max_unzip_size`; sets both aggregates when present.
    pub max_unzip_size: Option<u64>,
    /// `OpenOptions::max_zip_entries`; sets the entry count when present.
    pub max_zip_entries: Option<u64>,
    /// `OpenOptions::crypt_limits` as given.
    #[cfg(feature = "encryption")]
    pub crypt: CryptLimits,
    /// `OpenOptions::vba_limits` as given.
    pub vba: VbaLimits,
}

impl LimitRequest {
    /// Captures the limit fields of `options`.
    pub(crate) fn from_options(options: &OpenOptions) -> Self {
        Self {
            open: options.limits,
            max_unzip_size: options.max_unzip_size,
            max_zip_entries: options
                .max_zip_entries
                .map(|entries| u64::try_from(entries).unwrap_or(u64::MAX)),
            #[cfg(feature = "encryption")]
            crypt: options.crypt_limits,
            vba: options.vba_limits,
        }
    }
}

/// Every limit an operation inherits from its workbook.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct LimitProfile {
    pub trust: Trust,
    pub open: OpenLimits,
    #[cfg(feature = "encryption")]
    pub crypt: CryptLimits,
    pub vba: VbaLimits,
    pub save: SaveLimits,
    pub stream: StreamLimits,
    pub traversal: TraversalLimits,
    pub formula: FormulaLimits,
    /// Skipped-event budget of the serde XML reader; `None` is unbounded.
    pub event_buffer: Option<NonZeroUsize>,
    pub csv_output_bytes: u64,
    pub svg_output_bytes: u64,
    pub repeated_getter_bytes: u64,
    pub style_scan_entries: usize,
}

impl LimitProfile {
    /// Today's finite defaults.
    pub(crate) const fn untrusted() -> Self {
        Self::for_trust(Trust::Untrusted)
    }

    /// The values Trusted selects when nothing was set explicitly.
    pub(crate) const fn trusted() -> Self {
        Self::for_trust(Trust::Trusted)
    }

    const fn for_trust(trust: Trust) -> Self {
        let untrusted = matches!(trust, Trust::Untrusted);
        Self {
            trust,
            open: OpenLimits::for_trust(trust),
            #[cfg(feature = "encryption")]
            crypt: CryptLimits::for_trust(trust),
            vba: VbaLimits::for_trust(trust),
            save: SaveLimits::for_trust(trust),
            stream: StreamLimits::for_trust(trust),
            traversal: TraversalLimits::for_trust(trust),
            formula: FormulaLimits::for_trust(trust),
            event_buffer: if untrusted {
                Some(UNTRUSTED_XML_EVENT_BUFFER)
            } else {
                None
            },
            csv_output_bytes: if untrusted { 64 * MIB } else { UNLIMITED },
            svg_output_bytes: if untrusted { 64 * MIB } else { UNLIMITED },
            repeated_getter_bytes: if untrusted { 256 * MIB } else { UNLIMITED },
            style_scan_entries: if untrusted { 130_860 } else { usize::MAX },
        }
    }

    /// Resolves the limits of a workbook at `trust` from what was requested
    /// at open. Open-time fields equal to their untrusted default count as
    /// unset and take the value of `trust`; other values are explicit and
    /// kept. `max_zip_entries` and `max_unzip_size` are always explicit.
    /// Open limits are validated for `trust`; encryption and VBA limits are
    /// validated where they are used, as before.
    pub(crate) fn resolve(trust: Trust, request: &LimitRequest) -> Result<Self> {
        let target = target_profile(trust);
        Ok(Self {
            trust,
            open: resolve_open(trust, request, &target.open)?,
            #[cfg(feature = "encryption")]
            crypt: resolve_crypt(&request.crypt, &target.crypt),
            vba: resolve_vba(&request.vba, &target.vba),
            save: target.save,
            stream: target.stream,
            traversal: target.traversal,
            formula: target.formula,
            event_buffer: target.event_buffer,
            csv_output_bytes: target.csv_output_bytes,
            svg_output_bytes: target.svg_output_bytes,
            repeated_getter_bytes: target.repeated_getter_bytes,
            style_scan_entries: target.style_scan_entries,
        })
    }

    /// Resolves the profile for `options` at `options.trust`.
    pub(crate) fn resolve_options(options: &OpenOptions) -> Result<Self> {
        Self::resolve(options.trust, &LimitRequest::from_options(options))
    }

    /// Returns the profile with trust raised to `trust`, keeping explicit
    /// open values. Lowering returns [`Error::InvalidArgument`]; the same
    /// level returns the profile unchanged.
    pub(crate) fn raised(&self, trust: Trust, request: &LimitRequest) -> Result<Self> {
        if trust == self.trust {
            return Ok(*self);
        }
        if trust < self.trust {
            return Err(Error::InvalidArgument(TRUST_LOWERING_ERROR.to_string()));
        }
        Self::resolve(trust, request)
    }
}

#[cfg(not(test))]
fn target_profile(trust: Trust) -> LimitProfile {
    LimitProfile::for_trust(trust)
}

#[cfg(test)]
fn target_profile(trust: Trust) -> LimitProfile {
    match trust {
        Trust::Untrusted => test_support::untrusted_defaults(),
        Trust::Trusted => LimitProfile::trusted(),
    }
}

/// Keeps `requested` unless it equals the untrusted default, in which case
/// the target value applies.
const fn pick(requested: u64, default: u64, target: u64) -> u64 {
    if requested == default {
        target
    } else {
        requested
    }
}

fn resolve_open(trust: Trust, request: &LimitRequest, target: &OpenLimits) -> Result<OpenLimits> {
    let default = OpenLimits::for_trust(Trust::Untrusted);
    let requested = &request.open;
    let mut out = OpenLimits {
        outer_input_bytes: pick(
            requested.outer_input_bytes,
            default.outer_input_bytes,
            target.outer_input_bytes,
        ),
        archive_entries: pick(
            requested.archive_entries,
            default.archive_entries,
            target.archive_entries,
        ),
        entry_declared_bytes: pick(
            requested.entry_declared_bytes,
            default.entry_declared_bytes,
            target.entry_declared_bytes,
        ),
        entry_actual_bytes: pick(
            requested.entry_actual_bytes,
            default.entry_actual_bytes,
            target.entry_actual_bytes,
        ),
        aggregate_declared_bytes: pick(
            requested.aggregate_declared_bytes,
            default.aggregate_declared_bytes,
            target.aggregate_declared_bytes,
        ),
        aggregate_actual_bytes: pick(
            requested.aggregate_actual_bytes,
            default.aggregate_actual_bytes,
            target.aggregate_actual_bytes,
        ),
        compression_ratio: pick(
            requested.compression_ratio,
            default.compression_ratio,
            target.compression_ratio,
        ),
        compression_ratio_floor_bytes: pick(
            requested.compression_ratio_floor_bytes,
            default.compression_ratio_floor_bytes,
            target.compression_ratio_floor_bytes,
        ),
        xml_bytes: pick(requested.xml_bytes, default.xml_bytes, target.xml_bytes),
        retained_package_bytes: pick(
            requested.retained_package_bytes,
            default.retained_package_bytes,
            target.retained_package_bytes,
        ),
        parsed_element_bytes: pick(
            requested.parsed_element_bytes,
            default.parsed_element_bytes,
            target.parsed_element_bytes,
        ),
    };
    if let Some(entries) = request.max_zip_entries {
        out.archive_entries = entries;
    }
    if let Some(bytes) = request.max_unzip_size {
        out.aggregate_declared_bytes = bytes;
        out.aggregate_actual_bytes = bytes;
    }
    out.validate_for(trust)
}

#[cfg(feature = "encryption")]
const fn resolve_crypt(requested: &CryptLimits, target: &CryptLimits) -> CryptLimits {
    let default = CryptLimits::for_trust(Trust::Untrusted);
    CryptLimits {
        outer_cfb_bytes: pick(
            requested.outer_cfb_bytes,
            default.outer_cfb_bytes,
            target.outer_cfb_bytes,
        ),
        named_stream_count: pick(
            requested.named_stream_count,
            default.named_stream_count,
            target.named_stream_count,
        ),
        named_stream_declared_bytes: pick(
            requested.named_stream_declared_bytes,
            default.named_stream_declared_bytes,
            target.named_stream_declared_bytes,
        ),
        named_stream_read_bytes: pick(
            requested.named_stream_read_bytes,
            default.named_stream_read_bytes,
            target.named_stream_read_bytes,
        ),
        encrypted_package_bytes: pick(
            requested.encrypted_package_bytes,
            default.encrypted_package_bytes,
            target.encrypted_package_bytes,
        ),
        kdf_iterations: pick(
            requested.kdf_iterations,
            default.kdf_iterations,
            target.kdf_iterations,
        ),
        kdf_work: pick(requested.kdf_work, default.kdf_work, target.kdf_work),
    }
}

const fn resolve_vba(requested: &VbaLimits, target: &VbaLimits) -> VbaLimits {
    let default = VbaLimits::for_trust(Trust::Untrusted);
    VbaLimits {
        input_bytes: pick(
            requested.input_bytes,
            default.input_bytes,
            target.input_bytes,
        ),
        cfb_stream_count: pick(
            requested.cfb_stream_count,
            default.cfb_stream_count,
            target.cfb_stream_count,
        ),
        cfb_stream_declared_bytes: pick(
            requested.cfb_stream_declared_bytes,
            default.cfb_stream_declared_bytes,
            target.cfb_stream_declared_bytes,
        ),
        cfb_aggregate_declared_bytes: pick(
            requested.cfb_aggregate_declared_bytes,
            default.cfb_aggregate_declared_bytes,
            target.cfb_aggregate_declared_bytes,
        ),
        cfb_stream_read_bytes: pick(
            requested.cfb_stream_read_bytes,
            default.cfb_stream_read_bytes,
            target.cfb_stream_read_bytes,
        ),
        cfb_aggregate_read_bytes: pick(
            requested.cfb_aggregate_read_bytes,
            default.cfb_aggregate_read_bytes,
            target.cfb_aggregate_read_bytes,
        ),
        compressed_bytes: pick(
            requested.compressed_bytes,
            default.compressed_bytes,
            target.compressed_bytes,
        ),
        module_count: pick(
            requested.module_count,
            default.module_count,
            target.module_count,
        ),
        chunk_count: pick(
            requested.chunk_count,
            default.chunk_count,
            target.chunk_count,
        ),
        module_decoded_bytes: pick(
            requested.module_decoded_bytes,
            default.module_decoded_bytes,
            target.module_decoded_bytes,
        ),
        aggregate_decoded_bytes: pick(
            requested.aggregate_decoded_bytes,
            default.aggregate_decoded_bytes,
            target.aggregate_decoded_bytes,
        ),
        retained_bytes: pick(
            requested.retained_bytes,
            default.retained_bytes,
            target.retained_bytes,
        ),
        output_bytes: pick(
            requested.output_bytes,
            default.output_bytes,
            target.output_bytes,
        ),
    }
}

/// True when `(operation, category, dimension)` names a limit that Trusted
/// lifts and `limit` equals its untrusted default. Excel specification
/// limits and limits Trusted keeps map to false.
pub(crate) const fn is_untrusted_default(
    operation: ResourceOperation,
    category: ResourceCategory,
    dimension: ResourceDimension,
    limit: u64,
) -> bool {
    profile_marks(
        &LimitProfile::untrusted(),
        operation,
        category,
        dimension,
        limit,
    )
}

/// The lifted-limit table behind [`is_untrusted_default`], evaluated
/// against the untrusted values in `profile`.
const fn profile_marks(
    profile: &LimitProfile,
    operation: ResourceOperation,
    category: ResourceCategory,
    dimension: ResourceDimension,
    limit: u64,
) -> bool {
    use ResourceCategory as C;
    use ResourceDimension as D;
    use ResourceOperation as O;

    let open = &profile.open;
    let vba = &profile.vba;
    let save = &profile.save;
    let stream = &profile.stream;
    let traversal = &profile.traversal;
    let formula = &profile.formula;
    match (operation, category, dimension) {
        (O::WorkbookOpen, C::Archive, D::InputBytes) => limit == open.outer_input_bytes,
        (O::WorkbookOpen, C::Archive, D::EntryCount) => limit == open.archive_entries,
        (O::WorkbookOpen, C::Archive, D::EntryDeclaredBytes) => limit == open.entry_declared_bytes,
        (O::WorkbookOpen, C::Archive, D::EntryActualBytes) => limit == open.entry_actual_bytes,
        (O::WorkbookOpen, C::Archive, D::AggregateDeclaredBytes) => {
            limit == open.aggregate_declared_bytes
        }
        (O::WorkbookOpen, C::Archive, D::AggregateActualBytes) => {
            limit == open.aggregate_actual_bytes
        }
        (O::WorkbookOpen, C::Archive, D::CompressionRatio) => limit == open.compression_ratio,
        (O::WorkbookOpen, C::Archive, D::RetainedBytes) => limit == open.retained_package_bytes,
        (O::WorkbookOpen, C::Xml, D::XmlBytes) => limit == open.xml_bytes,
        (O::WorkbookOpen, C::Xml, D::RetainedBytes) => limit == open.parsed_element_bytes,
        // Lazy worksheet reads and streaming-reader spools use the open
        // limits for one XML part.
        (O::StreamRead, C::Streaming, D::XmlBytes) => {
            limit == open.xml_bytes || limit == open.entry_actual_bytes
        }
        #[cfg(feature = "encryption")]
        (O::Encrypt | O::Decrypt, C::Container, D::InputBytes) => {
            limit == profile.crypt.outer_cfb_bytes
        }
        #[cfg(feature = "encryption")]
        (O::Encrypt | O::Decrypt, C::Container, D::StreamCount) => {
            limit == profile.crypt.named_stream_count
        }
        #[cfg(feature = "encryption")]
        (O::Encrypt | O::Decrypt, C::Container, D::AggregateDeclaredBytes) => {
            limit == profile.crypt.named_stream_declared_bytes
        }
        #[cfg(feature = "encryption")]
        (O::Encrypt | O::Decrypt, C::Container, D::AggregateActualBytes) => {
            limit == profile.crypt.named_stream_read_bytes
        }
        #[cfg(feature = "encryption")]
        (O::Encrypt | O::Decrypt, C::Encryption, D::InputBytes) => {
            limit == profile.crypt.encrypted_package_bytes
        }
        #[cfg(feature = "encryption")]
        (O::Encrypt | O::Decrypt, C::Encryption, D::IterationCount) => {
            limit == profile.crypt.kdf_iterations
        }
        #[cfg(feature = "encryption")]
        (O::Encrypt | O::Decrypt, C::Encryption, D::OperationCount) => {
            limit == profile.crypt.kdf_work
        }
        (O::MacroRead, C::Macro, D::InputBytes) => {
            limit == vba.input_bytes || limit == vba.compressed_bytes
        }
        (O::MacroRead, C::Macro, D::StreamCount) => limit == vba.cfb_stream_count,
        (O::MacroRead, C::Macro, D::EntryDeclaredBytes) => limit == vba.cfb_stream_declared_bytes,
        (O::MacroRead, C::Macro, D::AggregateDeclaredBytes) => {
            limit == vba.cfb_aggregate_declared_bytes
        }
        (O::MacroRead, C::Macro, D::EntryActualBytes) => limit == vba.cfb_stream_read_bytes,
        (O::MacroRead, C::Macro, D::AggregateActualBytes) => limit == vba.cfb_aggregate_read_bytes,
        (O::MacroRead, C::Macro, D::ModuleCount) => limit == vba.module_count,
        (O::MacroRead, C::Macro, D::ChunkCount) => limit == vba.chunk_count,
        (O::MacroRead, C::Macro, D::OutputBytes) => {
            limit == vba.module_decoded_bytes
                || limit == vba.aggregate_decoded_bytes
                || limit == vba.output_bytes
        }
        (O::MacroRead, C::Macro, D::RetainedBytes) => limit == vba.retained_bytes,
        (O::WorkbookSave, C::Output, D::OutputBytes) => limit == save.output_bytes,
        (O::WorkbookSave, C::Output, D::XmlBytes) => limit == save.xml_part_bytes,
        (O::WorkbookSave, C::Output, D::RowCount) => limit == save.row_count,
        (O::WorkbookSave, C::Output, D::CellCount) => limit == save.cell_count,
        // The stream row count is Excel's row limit and stays.
        (O::StreamWrite, C::Streaming, D::CellCount) => limit == stream.cell_count,
        (O::StreamWrite, C::Streaming, D::XmlBytes) => limit == stream.row_xml_bytes,
        (O::StreamWrite, C::Streaming, D::OutputBytes) => limit == stream.output_bytes,
        (O::StreamWrite, C::Streaming, D::CollectionCount) => limit == stream.config_count,
        (O::StreamWrite, C::Streaming, D::RetainedBytes) => limit == stream.config_bytes,
        // Traversal rows and columns are Excel's grid and stay.
        (O::DataTraverse, C::Traversal, D::CellCount | D::CollectionCount) => {
            limit == traversal.max_cells()
        }
        (O::DataTraverse, C::Traversal, D::OutputBytes | D::RetainedBytes) => {
            limit == traversal.max_output_bytes()
        }
        (O::DataTraverse, C::Output, D::OutputBytes) => limit == profile.repeated_getter_bytes,
        (O::Render, C::Traversal, D::CellCount) => limit == traversal.max_cells(),
        (O::Render, C::Output, D::OutputBytes) => {
            limit == profile.svg_output_bytes || limit == traversal.max_output_bytes()
        }
        (O::Export, C::Output, D::OutputBytes) => limit == profile.csv_output_bytes,
        (O::FormulaParse | O::FormulaMutate | O::FormulaCalculate, C::Formula, dimension) => {
            formula_marks(formula, dimension, limit)
        }
        _ => false,
    }
}

/// Formula rows of the lifted-limit table. The per-formula input size and
/// the evaluation recursion depth stay under Trusted and map to false.
const fn formula_marks(formula: &FormulaLimits, dimension: ResourceDimension, limit: u64) -> bool {
    use ResourceDimension as D;
    match dimension {
        D::InputBytes => limit == formula.operation_input_bytes,
        D::NestingDepth => {
            limit == formula.per_formula_nesting_depth
                || limit == formula.per_formula_binary_chain_depth
        }
        D::TokenCount => limit == formula.per_formula_tokens || limit == formula.operation_tokens,
        D::NodeCount => {
            limit == formula.per_formula_ast_nodes || limit == formula.operation_ast_nodes
        }
        D::RetainedBytes => limit == formula.per_formula_read_bytes,
        D::OutputBytes => {
            limit == formula.per_formula_output_bytes
                || limit == formula.operation_output_bytes
                || limit == formula.operation_read_bytes
        }
        D::RangeCellCount => limit == formula.operation_range_cells,
        D::DependencyEdgeCount => limit == formula.operation_dependency_edges,
        D::OperationCount => {
            limit == formula.operation_ready_queue_ops
                || limit == formula.operation_evaluation_steps
        }
        D::MatchWork => limit == formula.operation_match_work,
        _ => false,
    }
}

/// Test-only hooks: lowered untrusted defaults and the heavy-test guard.
#[cfg(test)]
pub(crate) mod test_support {
    use std::cell::Cell;

    use super::{profile_marks, LimitProfile, Trust};
    use crate::resource::{ResourceCategory, ResourceDimension, ResourceOperation};

    thread_local! {
        static UNTRUSTED_OVERRIDE: Cell<Option<LimitProfile>> = const { Cell::new(None) };
    }

    struct RestoreOverride(Option<LimitProfile>);

    impl Drop for RestoreOverride {
        fn drop(&mut self) {
            UNTRUSTED_OVERRIDE.with(|state| state.set(self.0));
        }
    }

    /// Runs `f` with the untrusted defaults of this thread patched by
    /// `patch`. Untrusted resolution and the trust hint read the patched
    /// values; the previous defaults return when `f` ends or panics.
    pub(crate) fn with_untrusted_defaults(patch: impl FnOnce(&mut LimitProfile), f: impl FnOnce()) {
        let mut profile = untrusted_defaults();
        patch(&mut profile);
        profile.trust = Trust::Untrusted;
        let _restore =
            RestoreOverride(UNTRUSTED_OVERRIDE.with(|state| state.replace(Some(profile))));
        f();
    }

    /// The untrusted defaults in effect on this thread.
    pub(crate) fn untrusted_defaults() -> LimitProfile {
        UNTRUSTED_OVERRIDE
            .with(Cell::get)
            .unwrap_or_else(LimitProfile::untrusted)
    }

    /// The trust hint for a patched default on this thread.
    pub(crate) fn is_overridden_default(
        operation: ResourceOperation,
        category: ResourceCategory,
        dimension: ResourceDimension,
        limit: u64,
    ) -> bool {
        UNTRUSTED_OVERRIDE
            .with(Cell::get)
            .is_some_and(|profile| profile_marks(&profile, operation, category, dimension, limit))
    }

    /// Fails the calling heavy test unless `SHEETKIT_HEAVY_TESTS` is `1`.
    pub(crate) fn require_heavy() {
        assert!(
            std::env::var("SHEETKIT_HEAVY_TESTS").as_deref() == Ok("1"),
            "heavy test: set SHEETKIT_HEAVY_TESTS=1 (see docs/contributing.md)"
        );
    }

    #[cfg(all(test, feature = "encryption"))]
    thread_local! {
        static ENCRYPTED_SPOOL_THRESHOLD: Cell<Option<u64>> = const { Cell::new(None) };
    }

    /// Runs `f` with the encrypted spool threshold of this thread set to
    /// `threshold` bytes; the previous value returns when `f` ends or
    /// panics.
    #[cfg(all(test, feature = "encryption"))]
    pub(crate) fn with_encrypted_spool_threshold(threshold: u64, f: impl FnOnce()) {
        struct Restore(Option<u64>);
        impl Drop for Restore {
            fn drop(&mut self) {
                ENCRYPTED_SPOOL_THRESHOLD.with(|state| state.set(self.0));
            }
        }
        let _restore =
            Restore(ENCRYPTED_SPOOL_THRESHOLD.with(|state| state.replace(Some(threshold))));
        f();
    }

    /// The encrypted spool threshold override of this thread, if any.
    #[cfg(all(test, feature = "encryption"))]
    pub(crate) fn encrypted_spool_threshold() -> Option<u64> {
        ENCRYPTED_SPOOL_THRESHOLD.with(Cell::get)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::resource::{ResourceLimitError, ResourceStage};

    #[test]
    fn untrusted_profile_equals_default_resolution() {
        assert_eq!(
            LimitProfile::resolve(Trust::Untrusted, &LimitRequest::default()).unwrap(),
            LimitProfile::untrusted()
        );
        assert_eq!(
            LimitProfile::resolve(Trust::Trusted, &LimitRequest::default()).unwrap(),
            LimitProfile::trusted()
        );
    }

    #[test]
    fn untrusted_profile_mirrors_existing_constants() {
        let profile = LimitProfile::untrusted();
        assert_eq!(
            profile.csv_output_bytes,
            crate::output::MAX_CSV_OUTPUT_BYTES
        );
        assert_eq!(
            profile.svg_output_bytes,
            crate::render::MAX_SVG_OUTPUT_BYTES
        );
        assert_eq!(
            profile.repeated_getter_bytes,
            crate::comment::MAX_REPEATED_GETTER_OUTPUT_BYTES
        );
        assert_eq!(
            profile.style_scan_entries,
            crate::style::MAX_SCANNED_STYLE_ENTRIES
        );
        assert_eq!(profile.event_buffer.map(NonZeroUsize::get), Some(4_194_304));
        let trusted = LimitProfile::trusted();
        assert_eq!(trusted.event_buffer, None);
        assert_eq!(trusted.csv_output_bytes, UNLIMITED);
        assert_eq!(trusted.svg_output_bytes, UNLIMITED);
        assert_eq!(trusted.repeated_getter_bytes, UNLIMITED);
        assert_eq!(trusted.style_scan_entries, usize::MAX);
    }

    #[test]
    fn lowered_untrusted_defaults_apply_to_resolution_and_hint() {
        let lowered = || {
            ResourceLimitError::exceeded(
                ResourceOperation::WorkbookOpen,
                ResourceCategory::Xml,
                ResourceDimension::XmlBytes,
                1024,
                1025,
                Some(ResourceStage::Read),
            )
            .unwrap()
        };
        test_support::with_untrusted_defaults(
            |profile| profile.open.xml_bytes = 1024,
            || {
                let untrusted =
                    LimitProfile::resolve(Trust::Untrusted, &LimitRequest::default()).unwrap();
                assert_eq!(untrusted.open.xml_bytes, 1024);
                let trusted = untrusted
                    .raised(Trust::Trusted, &LimitRequest::default())
                    .unwrap();
                assert_eq!(trusted.open.xml_bytes, UNLIMITED);
                assert!(lowered().suggests_trust());
            },
        );
        let restored = LimitProfile::resolve(Trust::Untrusted, &LimitRequest::default()).unwrap();
        assert_eq!(restored, LimitProfile::untrusted());
        assert!(!lowered().suggests_trust());
    }

    #[test]
    fn require_heavy_fails_without_the_flag() {
        let flag_set = std::env::var("SHEETKIT_HEAVY_TESTS").as_deref() == Ok("1");
        let outcome = std::panic::catch_unwind(test_support::require_heavy);
        if flag_set {
            assert!(outcome.is_ok());
            return;
        }
        let payload = outcome.unwrap_err();
        let message = payload
            .downcast_ref::<String>()
            .map(String::as_str)
            .or_else(|| payload.downcast_ref::<&str>().copied());
        assert_eq!(
            message,
            Some("heavy test: set SHEETKIT_HEAVY_TESTS=1 (see docs/contributing.md)")
        );
    }

    #[test]
    fn bound_violation_reports_todays_shape() {
        assert_eq!(bound_violation(Trust::Untrusted, 5, 10, UNLIMITED), None);
        assert_eq!(bound_violation(Trust::Untrusted, 10, 10, UNLIMITED), None);
        assert_eq!(
            bound_violation(Trust::Untrusted, 11, 10, UNLIMITED),
            Some((10, 11))
        );
        assert_eq!(
            bound_violation(Trust::Untrusted, 0, 10, UNLIMITED),
            Some((10, 11))
        );
        assert_eq!(
            bound_violation(Trust::Trusted, 0, 10, UNLIMITED),
            Some((10, 11))
        );
        assert_eq!(
            bound_violation(Trust::Trusted, u64::MAX, 10, UNLIMITED),
            None
        );
        assert_eq!(
            bound_violation(Trust::Trusted, 129, 128, 128),
            Some((128, 129))
        );
    }

    #[test]
    fn crate_validators_lift_ceilings_only_when_trusted() {
        let open = OpenLimits {
            xml_bytes: 2 * 1024 * MIB,
            ..OpenLimits::default()
        };
        assert!(open.validate_for(Trust::Untrusted).is_err());
        assert_eq!(open.validate_for(Trust::Trusted).unwrap(), open);

        let vba = VbaLimits {
            module_count: 1 << 20,
            ..VbaLimits::default()
        };
        assert!(vba.validate_for(Trust::Untrusted).is_err());
        assert_eq!(vba.validate_for(Trust::Trusted).unwrap(), vba);
        assert!(VbaLimits {
            module_count: 0,
            ..VbaLimits::for_trust(Trust::Trusted)
        }
        .validate_for(Trust::Trusted)
        .is_err());

        #[cfg(feature = "encryption")]
        {
            let crypt = CryptLimits {
                kdf_iterations: 100_000_000,
                ..CryptLimits::default()
            };
            let error = crypt
                .validate_for(ResourceOperation::Encrypt, Trust::Untrusted)
                .unwrap_err();
            assert_eq!(
                error.resource_metadata().unwrap().operation(),
                ResourceOperation::Encrypt
            );
            assert_eq!(
                crypt
                    .validate_for(ResourceOperation::Encrypt, Trust::Trusted)
                    .unwrap(),
                crypt
            );
        }

        let formula = FormulaLimits {
            operation_range_cells: u64::MAX,
            per_formula_tokens: 1 << 20,
            ..FormulaLimits::secure_default()
        };
        assert!(crate::formula::FormulaBudget::for_calculation(formula).is_err());
        crate::formula::FormulaBudget::for_calculation_with_trust(formula, Trust::Trusted).unwrap();
        crate::formula::FormulaBudget::for_parse_with_trust(formula, Trust::Trusted).unwrap();
        crate::formula::FormulaBudget::for_mutation_with_trust(formula, Trust::Trusted).unwrap();
        // Zero stays accepted, as it always was for formula limits.
        let zero = FormulaLimits {
            operation_tokens: 0,
            ..FormulaLimits::for_trust(Trust::Trusted)
        };
        crate::formula::FormulaBudget::for_parse_with_trust(zero, Trust::Trusted).unwrap();
    }

    #[test]
    fn stack_bound_formula_ceilings_apply_when_trusted() {
        let trusted = FormulaLimits::for_trust(Trust::Trusted);
        for (limits, dimension, ceiling) in [
            (
                FormulaLimits {
                    per_formula_nesting_depth: 129,
                    ..trusted
                },
                ResourceDimension::NestingDepth,
                128,
            ),
            (
                FormulaLimits {
                    per_formula_binary_chain_depth: 4_097,
                    ..trusted
                },
                ResourceDimension::NestingDepth,
                4_096,
            ),
        ] {
            for build in [
                crate::formula::FormulaBudget::for_parse_with_trust,
                crate::formula::FormulaBudget::for_mutation_with_trust,
                crate::formula::FormulaBudget::for_calculation_with_trust,
            ] {
                let error = build(limits, Trust::Trusted).unwrap_err();
                let metadata = error.resource_metadata().unwrap();
                assert_eq!(metadata.dimension(), dimension);
                assert_eq!(metadata.limit(), ceiling);
                assert_eq!(metadata.stage(), Some(ResourceStage::Validate));
            }
        }
        crate::formula::FormulaBudget::for_parse_with_trust(trusted, Trust::Trusted).unwrap();
        assert!(crate::formula::FormulaBudget::for_parse(trusted).is_err());
    }

    #[test]
    fn unlimited_limits_do_not_overflow() {
        use crate::workbook::budget::OpenBudget;

        let max = u64::MAX;
        let mut open =
            OpenBudget::new_for(OpenLimits::for_trust(Trust::Trusted), Trust::Trusted).unwrap();
        open.check_outer_input(max).unwrap();
        open.charge_retained(max).unwrap();
        open.charge_retained(max).unwrap();
        open.preflight_entry(max, 1).unwrap();
        open.preflight_entry(max, max).unwrap();
        open.charge_actual(max, max, 1, true).unwrap();
        open.charge_actual(max, max, max, false).unwrap();
        assert!(open.pending_error().is_none());
        assert_eq!(
            OpenLimits::for_trust(Trust::Trusted).central_directory_bytes(),
            max
        );

        let traversal = TraversalLimits::for_trust(Trust::Trusted);
        crate::traversal::check_limit(ResourceDimension::CellCount, traversal.max_cells(), max)
            .unwrap();
        crate::traversal::checked_output_add(max - 1, 1, traversal).unwrap();
        crate::traversal::checked_output_mul(max, 1, traversal).unwrap();
        assert!(crate::traversal::checked_output_add(max, 1, traversal).is_err());
        assert!(crate::traversal::checked_output_mul(max, 2, traversal).is_err());
        let rect = crate::traversal::CheckedRect::new(1, 1_048_576, 1, 16_384, traversal).unwrap();
        assert_eq!(rect.cell_count(), 1_048_576 * 16_384);

        let formula = crate::formula::FormulaBudget::for_calculation_with_trust(
            FormulaLimits::for_trust(Trust::Trusted),
            Trust::Trusted,
        )
        .unwrap();
        formula.charge_range_cells(max).unwrap();
        formula.charge_range_cells(max).unwrap();
        formula.charge_dependency_edges(max).unwrap();
        formula.charge_ready_queue_ops(max).unwrap();
        formula.check_ready_queue_ops(max).unwrap();
        formula.charge_evaluation_steps(max).unwrap();
        formula.charge_match_work(max).unwrap();
        formula.charge_output_bytes(max).unwrap();
        formula.charge_read_bytes(max).unwrap();
        formula.charge_formula_read_bytes(max).unwrap();
        formula.check_output_bytes(max).unwrap();
        formula.charge_mutation_input_total(max).unwrap();
        formula.charge_mutation_output(max).unwrap();
        formula.charge_mutation_cells(max).unwrap();
        // Limits Trusted keeps still apply.
        assert!(formula.check_input(max).is_err());
        assert!(formula.check_nesting(max).is_err());
        assert!(formula.check_binary_chain(max).is_err());
        assert!(formula.check_evaluation_depth(max).is_err());

        crate::vba::assert_unlimited_budget_does_not_overflow(max);

        #[cfg(feature = "encryption")]
        {
            let mut crypt = crate::crypt::CryptBudget::new_for(
                ResourceOperation::Decrypt,
                CryptLimits::for_trust(Trust::Trusted),
                Trust::Trusted,
            )
            .unwrap();
            crypt.check_outer_cfb(max).unwrap();
            crypt.check_stream_count(max).unwrap();
            crypt.check_stream_declared(max).unwrap();
            crypt.check_encrypted_package(max).unwrap();
            assert_eq!(crypt.remaining_stream_read(), max);
            crypt.charge_stream_read(max).unwrap();
            crypt.charge_stream_read(max).unwrap();
            crypt.reserve_kdf(max, max).unwrap();
            crypt.reserve_kdf(max, max).unwrap();
        }

        let save = SaveLimits::for_trust(Trust::Trusted);
        assert_eq!(save.validate_for(Trust::Trusted).unwrap(), save);
        let stream = StreamLimits::for_trust(Trust::Trusted);
        assert_eq!(stream.validate_for(Trust::Trusted).unwrap(), stream);
    }
}
