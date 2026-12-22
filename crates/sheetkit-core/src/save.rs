//! Finite resource limits and durability options for workbook and
//! streamed-sheet serialization.

use crate::error::{Error, Result};
use crate::resource::{
    ResourceCategory, ResourceDimension, ResourceLimitError, ResourceOperation, ResourceStage,
};
use crate::trust::{bound_violation, Trust, UNLIMITED};
use std::path::Path;

const MIB: u64 = 1024 * 1024;
const GIB: u64 = 1024 * MIB;

/// Default maximum compressed bytes emitted by one workbook save.
pub const DEFAULT_SAVE_OUTPUT_BYTES: u64 = 512 * MIB;
/// Default maximum bytes emitted by one serialized XML part.
pub const DEFAULT_SAVE_XML_PART_BYTES: u64 = 128 * MIB;
/// Default maximum occupied rows serialized by one workbook save.
pub const DEFAULT_SAVE_ROWS: u64 = 10_000_000;
/// Default maximum occupied cells serialized by one workbook save.
pub const DEFAULT_SAVE_CELLS: u64 = 10_000_000;

/// Default maximum bytes in one streamed row XML fragment.
pub const DEFAULT_STREAM_ROW_XML_BYTES: u64 = 16 * MIB;
/// Default maximum bytes in one streamed worksheet's row fragments.
pub const DEFAULT_STREAM_OUTPUT_BYTES: u64 = 512 * MIB;
/// Default maximum occupied rows accepted by one stream writer.
pub const DEFAULT_STREAM_ROWS: u64 = 1_048_576;
/// Default maximum cell slots accepted by one stream writer.
pub const DEFAULT_STREAM_CELLS: u64 = 10_000_000;
/// Default maximum distinct stream configuration entries.
pub const DEFAULT_STREAM_CONFIG_COUNT: u64 = 100_000;
/// Default maximum retained bytes used by stream configuration.
pub const DEFAULT_STREAM_CONFIG_BYTES: u64 = 16 * MIB;

const HARD_SAVE_OUTPUT_BYTES: u64 = 2 * GIB;
const HARD_SAVE_XML_PART_BYTES: u64 = 512 * MIB;
const HARD_SAVE_ROWS: u64 = 100_000_000;
const HARD_SAVE_CELLS: u64 = 100_000_000;
const HARD_STREAM_ROW_XML_BYTES: u64 = 128 * MIB;
const HARD_STREAM_OUTPUT_BYTES: u64 = 2 * GIB;
const HARD_STREAM_ROWS: u64 = 1_048_576;
const HARD_STREAM_CELLS: u64 = 100_000_000;
const HARD_STREAM_CONFIG_COUNT: u64 = 1_000_000;
const HARD_STREAM_CONFIG_BYTES: u64 = 128 * MIB;

/// Finite limits for one workbook save operation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct SaveLimits {
    /// Maximum compressed archive or encrypted-container output bytes.
    pub output_bytes: u64,
    /// Maximum serialized bytes in one XML package part.
    pub xml_part_bytes: u64,
    /// Maximum occupied rows serialized across the workbook.
    pub row_count: u64,
    /// Maximum occupied cells serialized across the workbook.
    pub cell_count: u64,
}

impl Default for SaveLimits {
    fn default() -> Self {
        Self::for_trust(Trust::Untrusted)
    }
}

impl SaveLimits {
    /// Limits selected by `trust` when nothing is set explicitly. Untrusted
    /// returns the finite defaults; Trusted lifts every limit.
    pub const fn for_trust(trust: Trust) -> Self {
        match trust {
            Trust::Untrusted => Self {
                output_bytes: DEFAULT_SAVE_OUTPUT_BYTES,
                xml_part_bytes: DEFAULT_SAVE_XML_PART_BYTES,
                row_count: DEFAULT_SAVE_ROWS,
                cell_count: DEFAULT_SAVE_CELLS,
            },
            Trust::Trusted => Self {
                output_bytes: UNLIMITED,
                xml_part_bytes: UNLIMITED,
                row_count: UNLIMITED,
                cell_count: UNLIMITED,
            },
        }
    }

    /// Largest supported finite values. These ceilings cannot be disabled.
    pub const fn hard_ceiling() -> Self {
        Self {
            output_bytes: HARD_SAVE_OUTPUT_BYTES,
            xml_part_bytes: HARD_SAVE_XML_PART_BYTES,
            row_count: HARD_SAVE_ROWS,
            cell_count: HARD_SAVE_CELLS,
        }
    }

    /// Validates the limits against the non-overridable hard ceilings.
    pub fn validate(self) -> Result<Self> {
        self.validate_for(Trust::Untrusted)
    }

    /// Validates explicit limits for `trust`: Untrusted accepts each value
    /// in `1..=` its hard ceiling, Trusted any value of at least 1. Returns
    /// the limits unchanged or a validation resource limit error.
    pub fn validate_for(self, trust: Trust) -> Result<Self> {
        validate_limits(
            ResourceOperation::WorkbookSave,
            trust,
            &[
                (
                    ResourceDimension::OutputBytes,
                    self.output_bytes,
                    HARD_SAVE_OUTPUT_BYTES,
                    UNLIMITED,
                ),
                (
                    ResourceDimension::XmlBytes,
                    self.xml_part_bytes,
                    HARD_SAVE_XML_PART_BYTES,
                    UNLIMITED,
                ),
                (
                    ResourceDimension::RowCount,
                    self.row_count,
                    HARD_SAVE_ROWS,
                    UNLIMITED,
                ),
                (
                    ResourceDimension::CellCount,
                    self.cell_count,
                    HARD_SAVE_CELLS,
                    UNLIMITED,
                ),
            ],
        )?;
        Ok(self)
    }
}

/// Durability policy for one path save.
///
/// Every path save writes a temporary file (prefix `.sheetkit-`) in the
/// destination directory and renames it over the destination. A failed save
/// or an application crash before the rename leaves the previous file intact;
/// a hard kill can leave an orphan temporary file behind.
///
/// - `durable: false` (default): no flush is requested. After a power loss or
///   operating-system crash shortly after a successful save, the destination
///   may hold the previous version, the new one, or, depending on the file
///   system and mount options, an empty or incomplete file.
/// - `durable: true`: the temporary file is flushed to storage before the
///   rename (`fsync`; `F_FULLFSYNC` on macOS, which costs several
///   milliseconds; `FlushFileBuffers` on Windows), and on Unix the parent
///   directory is synced after the rename. A failed directory sync returns
///   [`Error::Io`] stating that the new file is already in place. Windows has
///   no directory sync, so that step is skipped there.
///
/// Network file systems and drives that ignore flush requests can weaken
/// either guarantee. Construct it with a struct literal or
/// `SaveOptions::default()`.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct SaveOptions {
    /// Flush the file and its directory entry to storage before returning.
    pub durable: bool,
}

/// How a path save treats a destination whose final path component is a
/// symbolic link.
///
/// Whatever the policy, a destination that exists but is not a regular file
/// (a directory, FIFO, socket, or device) is refused with [`Error::Io`].
/// Symbolic links in the parent directories are resolved by the operating
/// system as usual.
///
/// [`Error::Io`]: crate::error::Error::Io
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub enum SaveSymlinkPolicy {
    /// Replace the file the link points to and keep the link (default).
    /// Chains of up to 40 links are followed. The final target must have an
    /// extension of the same workbook format as the path passed to the save;
    /// otherwise the save fails with [`Error::Io`] of kind
    /// `InvalidInput` before anything is written. Anyone who can create files
    /// in the destination directory can therefore choose which workbook file
    /// of the same format the save replaces.
    #[default]
    Follow,
    /// Fail with [`Error::Io`] of kind `InvalidInput`
    /// when the destination is a symbolic link. A link created after that
    /// check is replaced by the new file, never written through. Use this
    /// when saving into a directory that other users can write to.
    Refuse,
}

/// Publish `bytes` at `path` through the same code path as a workbook save, for
/// files derived from a workbook such as a CSV export.
///
/// The bytes go to a temporary file (prefix `.sheetkit-`) in the destination
/// directory, which is flushed to storage and renamed over the destination; a
/// failure leaves the previous file intact. As with a workbook save, a new file
/// gets mode 0666 narrowed by the umask and an existing file keeps its
/// permissions (Unix).
///
/// `symlinks` decides how a destination that is a symbolic link is treated.
/// With [`SaveSymlinkPolicy::Follow`] the final target must have the same
/// extension as `path` (for a workbook extension, the same workbook format).
///
/// # Errors
///
/// Returns [`Error::Io`] when the destination is refused by the symlink rules,
/// is not a regular file, or cannot be written.
pub fn write_file_atomic(path: &Path, bytes: &[u8], symlinks: SaveSymlinkPolicy) -> Result<()> {
    symlinks.publish(path, bytes)
}

/// Finite limits for one streamed-sheet construction operation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct StreamLimits {
    /// Maximum occupied rows accepted by the writer.
    pub row_count: u64,
    /// Maximum cell slots accepted by the writer.
    pub cell_count: u64,
    /// Maximum serialized bytes in one row XML fragment.
    pub row_xml_bytes: u64,
    /// Maximum serialized bytes across all row XML fragments.
    pub output_bytes: u64,
    /// Maximum distinct column, merge, and pane configuration entries.
    pub config_count: u64,
    /// Maximum retained bytes used by stream configuration.
    pub config_bytes: u64,
}

impl Default for StreamLimits {
    fn default() -> Self {
        Self::for_trust(Trust::Untrusted)
    }
}

impl StreamLimits {
    /// Limits selected by `trust` when nothing is set explicitly. Untrusted
    /// returns the finite defaults; Trusted keeps Excel's row count and
    /// lifts every other limit.
    pub const fn for_trust(trust: Trust) -> Self {
        match trust {
            Trust::Untrusted => Self {
                row_count: DEFAULT_STREAM_ROWS,
                cell_count: DEFAULT_STREAM_CELLS,
                row_xml_bytes: DEFAULT_STREAM_ROW_XML_BYTES,
                output_bytes: DEFAULT_STREAM_OUTPUT_BYTES,
                config_count: DEFAULT_STREAM_CONFIG_COUNT,
                config_bytes: DEFAULT_STREAM_CONFIG_BYTES,
            },
            Trust::Trusted => Self {
                row_count: HARD_STREAM_ROWS,
                cell_count: UNLIMITED,
                row_xml_bytes: UNLIMITED,
                output_bytes: UNLIMITED,
                config_count: UNLIMITED,
                config_bytes: UNLIMITED,
            },
        }
    }

    /// Largest supported finite values. These ceilings cannot be disabled.
    pub const fn hard_ceiling() -> Self {
        Self {
            row_count: HARD_STREAM_ROWS,
            cell_count: HARD_STREAM_CELLS,
            row_xml_bytes: HARD_STREAM_ROW_XML_BYTES,
            output_bytes: HARD_STREAM_OUTPUT_BYTES,
            config_count: HARD_STREAM_CONFIG_COUNT,
            config_bytes: HARD_STREAM_CONFIG_BYTES,
        }
    }

    /// Validates the limits against the non-overridable hard ceilings.
    pub fn validate(self) -> Result<Self> {
        self.validate_for(Trust::Untrusted)
    }

    /// Validates explicit limits for `trust`: the row count must be in
    /// `1..=1,048,576` in both modes; Untrusted accepts every other value in
    /// `1..=` its hard ceiling, Trusted any value of at least 1. Returns the
    /// limits unchanged or a validation resource limit error.
    pub fn validate_for(self, trust: Trust) -> Result<Self> {
        validate_limits(
            ResourceOperation::StreamWrite,
            trust,
            &[
                (
                    ResourceDimension::RowCount,
                    self.row_count,
                    HARD_STREAM_ROWS,
                    HARD_STREAM_ROWS,
                ),
                (
                    ResourceDimension::CellCount,
                    self.cell_count,
                    HARD_STREAM_CELLS,
                    UNLIMITED,
                ),
                (
                    ResourceDimension::XmlBytes,
                    self.row_xml_bytes,
                    HARD_STREAM_ROW_XML_BYTES,
                    UNLIMITED,
                ),
                (
                    ResourceDimension::OutputBytes,
                    self.output_bytes,
                    HARD_STREAM_OUTPUT_BYTES,
                    UNLIMITED,
                ),
                (
                    ResourceDimension::CollectionCount,
                    self.config_count,
                    HARD_STREAM_CONFIG_COUNT,
                    UNLIMITED,
                ),
                (
                    ResourceDimension::RetainedBytes,
                    self.config_bytes,
                    HARD_STREAM_CONFIG_BYTES,
                    UNLIMITED,
                ),
            ],
        )?;
        Ok(self)
    }
}

pub(crate) fn resource_limit(
    operation: ResourceOperation,
    category: ResourceCategory,
    dimension: ResourceDimension,
    limit: u64,
    observed: u64,
    stage: ResourceStage,
) -> Error {
    ResourceLimitError::exceeded(
        operation,
        category,
        dimension,
        limit,
        observed.max(limit.saturating_add(1)),
        Some(stage),
    )
    .map(Error::from)
    .unwrap_or_else(|| Error::Internal("invalid save resource limit state".to_string()))
}

fn validate_limits(
    operation: ResourceOperation,
    trust: Trust,
    limits: &[(ResourceDimension, u64, u64, u64)],
) -> Result<()> {
    for &(dimension, value, untrusted, trusted) in limits {
        if let Some((limit, observed)) = bound_violation(trust, value, untrusted, trusted) {
            return Err(resource_limit(
                operation,
                ResourceCategory::Output,
                dimension,
                limit,
                observed,
                ResourceStage::Validate,
            ));
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn defaults_are_finite_and_hard_ceilings_are_enforced() {
        SaveLimits::default().validate().unwrap();
        StreamLimits::default().validate().unwrap();

        let error = SaveLimits {
            output_bytes: HARD_SAVE_OUTPUT_BYTES + 1,
            ..SaveLimits::default()
        }
        .validate()
        .unwrap_err();
        assert_eq!(
            error.resource_metadata().unwrap().dimension(),
            ResourceDimension::OutputBytes
        );

        let error = StreamLimits {
            row_xml_bytes: HARD_STREAM_ROW_XML_BYTES + 1,
            ..StreamLimits::default()
        }
        .validate()
        .unwrap_err();
        assert_eq!(
            error.resource_metadata().unwrap().operation(),
            ResourceOperation::StreamWrite
        );
    }
}
