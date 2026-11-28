use crate::error::{Error, Result};
use crate::resource::{
    ResourceCategory, ResourceDimension, ResourceLimitError, ResourceOperation, ResourceStage,
};
use crate::trust::{bound_violation, Trust, UNLIMITED};

const MIB: u64 = 1024 * 1024;

/// Central-directory bytes allowed per permitted archive entry. A typical
/// package entry uses well under 200 bytes (46 fixed bytes plus its name and
/// a few small extra fields), so 1 KiB leaves wide margin while bounding the
/// names, extra fields and comments the archive index retains.
const CENTRAL_DIRECTORY_BYTES_PER_ENTRY: u64 = 1024;

/// Finite limits applied to one workbook-open operation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct OpenLimits {
    /// Maximum bytes in the outer ZIP or container input.
    pub outer_input_bytes: u64,
    /// Maximum central-directory entry count.
    pub archive_entries: u64,
    /// Maximum size declared by one archive entry.
    pub entry_declared_bytes: u64,
    /// Maximum bytes actually read from one archive entry.
    pub entry_actual_bytes: u64,
    /// Maximum sum of archive entry declared sizes.
    pub aggregate_declared_bytes: u64,
    /// Maximum cumulative bytes actually read from archive entries.
    pub aggregate_actual_bytes: u64,
    /// Maximum uncompressed-to-compressed ratio for one entry.
    pub compression_ratio: u64,
    /// Decompressed entry size at or below which the ratio is not enforced.
    /// Above it, the ratio applies to the whole entry. Non-empty entries with
    /// zero compressed bytes are always rejected. `0` enforces every entry.
    pub compression_ratio_floor_bytes: u64,
    /// Maximum bytes actually read from one XML part.
    pub xml_bytes: u64,
    /// Maximum raw package bytes retained by the resulting workbook.
    pub retained_package_bytes: u64,
    /// Maximum fixed-size bytes of the list elements that typed XML parsing
    /// creates during one open or one lazy sheet hydration, such as shared
    /// string items and runs, style records, and relationships. Each kept
    /// element is charged `size_of` of its type; heap data the element owns
    /// is not counted, and vector growth can briefly use up to about twice
    /// the charged bytes. Worksheet rows and cells are not counted.
    /// Exceeding it fails the open (or the hydrating read) with an
    /// [`Xml`](crate::ResourceCategory::Xml) /
    /// [`RetainedBytes`](crate::ResourceDimension::RetainedBytes) resource
    /// limit error whose limit is this value. Defaults to 1 GiB.
    pub parsed_element_bytes: u64,
}

impl Default for OpenLimits {
    fn default() -> Self {
        Self::for_trust(Trust::Untrusted)
    }
}

impl OpenLimits {
    /// Limits selected by `trust` when nothing is set explicitly.
    /// Untrusted returns the finite defaults; Trusted lifts every limit
    /// except the compression-ratio floor, which has no effect while the
    /// ratio is unlimited.
    pub const fn for_trust(trust: Trust) -> Self {
        match trust {
            Trust::Untrusted => Self {
                outer_input_bytes: 128 * MIB,
                archive_entries: 4_096,
                entry_declared_bytes: 256 * MIB,
                entry_actual_bytes: 256 * MIB,
                aggregate_declared_bytes: 512 * MIB,
                aggregate_actual_bytes: 512 * MIB,
                compression_ratio: 100,
                compression_ratio_floor_bytes: 8 * MIB,
                xml_bytes: 256 * MIB,
                retained_package_bytes: 512 * MIB,
                parsed_element_bytes: 1024 * MIB,
            },
            Trust::Trusted => Self {
                outer_input_bytes: UNLIMITED,
                archive_entries: UNLIMITED,
                entry_declared_bytes: UNLIMITED,
                entry_actual_bytes: UNLIMITED,
                aggregate_declared_bytes: UNLIMITED,
                aggregate_actual_bytes: UNLIMITED,
                compression_ratio: UNLIMITED,
                compression_ratio_floor_bytes: 8 * MIB,
                xml_bytes: UNLIMITED,
                retained_package_bytes: UNLIMITED,
                parsed_element_bytes: UNLIMITED,
            },
        }
    }

    /// Largest central directory accepted before any entry is parsed,
    /// derived from the entry-count limit.
    pub(crate) const fn central_directory_bytes(self) -> u64 {
        self.archive_entries
            .saturating_mul(CENTRAL_DIRECTORY_BYTES_PER_ENTRY)
    }

    /// Largest values an untrusted open accepts for explicitly set limits.
    /// Trusted opens are not bound by them: they accept any count, byte, or
    /// ratio limit of at least 1 and any compression-ratio floor.
    pub const fn hard_ceiling() -> Self {
        Self {
            outer_input_bytes: 2 * 1024 * MIB,
            archive_entries: 65_536,
            entry_declared_bytes: 1024 * MIB,
            entry_actual_bytes: 1024 * MIB,
            aggregate_declared_bytes: 4 * 1024 * MIB,
            aggregate_actual_bytes: 4 * 1024 * MIB,
            compression_ratio: 1_000,
            compression_ratio_floor_bytes: 1024 * MIB,
            xml_bytes: 1024 * MIB,
            retained_package_bytes: 2 * 1024 * MIB,
            parsed_element_bytes: 4 * 1024 * MIB,
        }
    }

    /// Validates explicit values for `trust`. Untrusted accepts each count
    /// and byte limit in `1..=` its hard ceiling and the ratio floor up to
    /// its ceiling; Trusted accepts any value of at least 1 and any floor.
    pub(crate) fn validate_for(self, trust: Trust) -> Result<Self> {
        let ceiling = Self::hard_ceiling();
        // The floor only relaxes enforcement, so zero (strictest) is allowed.
        if trust == Trust::Untrusted
            && self.compression_ratio_floor_bytes > ceiling.compression_ratio_floor_bytes
        {
            return Err(limit_error(
                ResourceDimension::CompressionRatioFloorBytes,
                ceiling.compression_ratio_floor_bytes,
                self.compression_ratio_floor_bytes,
                ResourceStage::Validate,
            ));
        }
        for (dimension, value, maximum) in [
            (
                ResourceDimension::InputBytes,
                self.outer_input_bytes,
                ceiling.outer_input_bytes,
            ),
            (
                ResourceDimension::EntryCount,
                self.archive_entries,
                ceiling.archive_entries,
            ),
            (
                ResourceDimension::EntryDeclaredBytes,
                self.entry_declared_bytes,
                ceiling.entry_declared_bytes,
            ),
            (
                ResourceDimension::EntryActualBytes,
                self.entry_actual_bytes,
                ceiling.entry_actual_bytes,
            ),
            (
                ResourceDimension::AggregateDeclaredBytes,
                self.aggregate_declared_bytes,
                ceiling.aggregate_declared_bytes,
            ),
            (
                ResourceDimension::AggregateActualBytes,
                self.aggregate_actual_bytes,
                ceiling.aggregate_actual_bytes,
            ),
            (
                ResourceDimension::CompressionRatio,
                self.compression_ratio,
                ceiling.compression_ratio,
            ),
            (
                ResourceDimension::XmlBytes,
                self.xml_bytes,
                ceiling.xml_bytes,
            ),
            (
                ResourceDimension::RetainedBytes,
                self.retained_package_bytes,
                ceiling.retained_package_bytes,
            ),
        ] {
            if let Some((limit, observed)) = bound_violation(trust, value, maximum, UNLIMITED) {
                return Err(limit_error(
                    dimension,
                    limit,
                    observed,
                    ResourceStage::Validate,
                ));
            }
        }
        if let Some((limit, observed)) = bound_violation(
            trust,
            self.parsed_element_bytes,
            ceiling.parsed_element_bytes,
            UNLIMITED,
        ) {
            return Err(parsed_element_limit_error(
                limit,
                observed,
                ResourceStage::Validate,
            ));
        }
        Ok(self)
    }
}

pub(crate) struct OpenBudget {
    limits: OpenLimits,
    aggregate_declared: u64,
    aggregate_actual: u64,
    retained: u64,
    violation: Option<ResourceLimitError>,
    integrity_violation: Option<String>,
}

impl OpenBudget {
    /// Creates a budget whose limits are validated for untrusted workbooks.
    #[cfg(test)]
    pub(crate) fn new(limits: OpenLimits) -> Result<Self> {
        Self::new_for(limits, Trust::Untrusted)
    }

    /// Creates a budget whose limits are validated for `trust`.
    pub(crate) fn new_for(limits: OpenLimits, trust: Trust) -> Result<Self> {
        Ok(Self {
            limits: limits.validate_for(trust)?,
            aggregate_declared: 0,
            aggregate_actual: 0,
            retained: 0,
            violation: None,
            integrity_violation: None,
        })
    }

    #[cfg(feature = "encryption")]
    pub(crate) const fn limits(&self) -> OpenLimits {
        self.limits
    }

    pub(crate) fn check_outer_input(&self, observed: u64) -> Result<()> {
        check(
            ResourceDimension::InputBytes,
            self.limits.outer_input_bytes,
            observed,
            ResourceStage::Inspect,
        )
    }

    pub(crate) fn charge_retained(&mut self, amount: u64) -> Result<()> {
        let observed = checked_total(self.retained, amount);
        check(
            ResourceDimension::RetainedBytes,
            self.limits.retained_package_bytes,
            observed,
            ResourceStage::Read,
        )?;
        self.retained = observed;
        Ok(())
    }

    pub(crate) fn preflight_entry(&mut self, declared: u64, compressed: u64) -> Result<()> {
        check(
            ResourceDimension::EntryDeclaredBytes,
            self.limits.entry_declared_bytes,
            declared,
            ResourceStage::Inspect,
        )?;
        let aggregate = checked_total(self.aggregate_declared, declared);
        check(
            ResourceDimension::AggregateDeclaredBytes,
            self.limits.aggregate_declared_bytes,
            aggregate,
            ResourceStage::Inspect,
        )?;
        check_ratio(declared, compressed, self.limits, ResourceStage::Inspect)?;
        self.aggregate_declared = aggregate;
        Ok(())
    }

    pub(crate) fn charge_actual(
        &mut self,
        entry_total: u64,
        amount: u64,
        compressed: u64,
        xml: bool,
    ) -> Result<u64> {
        let entry_observed = checked_total(entry_total, amount);
        check(
            ResourceDimension::EntryActualBytes,
            self.limits.entry_actual_bytes,
            entry_observed,
            ResourceStage::Read,
        )?;
        if xml {
            check(
                ResourceDimension::XmlBytes,
                self.limits.xml_bytes,
                entry_observed,
                ResourceStage::Read,
            )?;
        }
        check_ratio(entry_observed, compressed, self.limits, ResourceStage::Read)?;
        let aggregate = checked_total(self.aggregate_actual, amount);
        check(
            ResourceDimension::AggregateActualBytes,
            self.limits.aggregate_actual_bytes,
            aggregate,
            ResourceStage::Read,
        )?;
        self.aggregate_actual = aggregate;
        Ok(entry_observed)
    }

    pub(crate) fn record_violation(&mut self, error: Error) {
        if self.violation.is_none() {
            if let Error::ResourceLimitExceeded(metadata) = error {
                self.violation = Some(metadata);
            }
        }
    }

    /// Record the first archive integrity failure observed while reading.
    pub(crate) fn record_integrity_violation(&mut self, message: String) {
        if self.integrity_violation.is_none() {
            self.integrity_violation = Some(message);
        }
    }

    /// Return the first recorded resource or integrity failure, if any.
    pub(crate) fn pending_error(&self) -> Option<Error> {
        if let Some(metadata) = self.violation {
            return Some(Error::ResourceLimitExceeded(metadata));
        }
        self.integrity_violation
            .as_ref()
            .map(|message| Error::Zip(message.clone()))
    }
}

fn checked_total(current: u64, amount: u64) -> u64 {
    let (total, overflowed) = current.overflowing_add(amount);
    if overflowed {
        u64::MAX
    } else {
        total
    }
}

fn check(
    dimension: ResourceDimension,
    limit: u64,
    observed: u64,
    stage: ResourceStage,
) -> Result<()> {
    if observed > limit {
        return Err(limit_error(dimension, limit, observed, stage));
    }
    Ok(())
}

/// Enforce the per-entry ratio once `actual` exceeds the configured floor.
/// A non-empty entry with zero compressed bytes is rejected regardless: as
/// a ratio resource error while the ratio is finite, and as a ZIP integrity
/// error when the ratio is unlimited.
fn check_ratio(
    actual: u64,
    compressed: u64,
    limits: OpenLimits,
    stage: ResourceStage,
) -> Result<()> {
    if compressed != 0 && actual <= limits.compression_ratio_floor_bytes {
        return Ok(());
    }
    if compressed == 0 && actual > 0 && limits.compression_ratio == UNLIMITED {
        return Err(Error::Zip(format!(
            "archive entry declares {actual} bytes but holds no compressed data"
        )));
    }
    let observed = if actual == 0 {
        0
    } else if compressed == 0 {
        u64::MAX
    } else {
        actual.div_ceil(compressed)
    };
    check(
        ResourceDimension::CompressionRatio,
        limits.compression_ratio,
        observed,
        stage,
    )
}

pub(crate) fn limit_error(
    dimension: ResourceDimension,
    limit: u64,
    observed: u64,
    stage: ResourceStage,
) -> Error {
    match ResourceLimitError::exceeded(
        ResourceOperation::WorkbookOpen,
        if dimension == ResourceDimension::XmlBytes {
            ResourceCategory::Xml
        } else {
            ResourceCategory::Archive
        },
        dimension,
        limit,
        observed,
        Some(stage),
    ) {
        Some(metadata) => Error::ResourceLimitExceeded(metadata),
        None => Error::Internal("invalid workbook resource limit state".to_string()),
    }
}

/// Error for the typed-element budget, configured by
/// `OpenLimits::parsed_element_bytes`. It reports the retained-bytes
/// dimension in the XML category, which keeps it apart from the archive
/// retained-bytes limit.
fn parsed_element_limit_error(limit: u64, observed: u64, stage: ResourceStage) -> Error {
    match ResourceLimitError::exceeded(
        ResourceOperation::WorkbookOpen,
        ResourceCategory::Xml,
        ResourceDimension::RetainedBytes,
        limit,
        observed,
        Some(stage),
    ) {
        Some(metadata) => Error::ResourceLimitExceeded(metadata),
        None => Error::Internal("invalid typed element budget state".to_string()),
    }
}

/// Error for an exhausted typed-element budget.
pub(crate) fn typed_element_limit_error(
    violation: sheetkit_xml::element_budget::ElementBudgetViolation,
) -> Error {
    parsed_element_limit_error(violation.limit, violation.observed, ResourceStage::Parse)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn exact_limit_is_accepted_and_one_over_is_rejected() {
        let mut budget = OpenBudget::new(OpenLimits {
            entry_actual_bytes: 8,
            ..OpenLimits::default()
        })
        .unwrap();
        assert_eq!(budget.charge_actual(0, 8, 8, false).unwrap(), 8);
        let error = budget.charge_actual(8, 1, 8, false).unwrap_err();
        assert_eq!(
            error.resource_metadata().unwrap().dimension(),
            ResourceDimension::EntryActualBytes
        );
    }

    #[test]
    fn checked_aggregate_overflow_fails_closed() {
        let mut budget = OpenBudget::new(OpenLimits::hard_ceiling()).unwrap();
        budget.aggregate_actual = u64::MAX - 1;
        let error = budget.charge_actual(0, 2, 2, false).unwrap_err();
        assert_eq!(error.resource_metadata().unwrap().observed(), u64::MAX);
    }

    #[test]
    fn non_empty_zero_compressed_entry_has_unbounded_ratio() {
        let mut budget = OpenBudget::new(OpenLimits::default()).unwrap();
        let error = budget.preflight_entry(1, 0).unwrap_err();
        assert_eq!(
            error.resource_metadata().unwrap().dimension(),
            ResourceDimension::CompressionRatio
        );
    }

    #[test]
    fn retained_and_ratio_boundaries_are_inclusive() {
        let mut budget = OpenBudget::new(OpenLimits {
            retained_package_bytes: 8,
            compression_ratio: 4,
            compression_ratio_floor_bytes: 0,
            ..OpenLimits::default()
        })
        .unwrap();
        budget.charge_retained(8).unwrap();
        assert_eq!(budget.charge_actual(0, 8, 2, false).unwrap(), 8);

        let retained = budget.charge_retained(1).unwrap_err();
        assert_eq!(
            retained.resource_metadata().unwrap().dimension(),
            ResourceDimension::RetainedBytes
        );
        let ratio = budget.charge_actual(0, 9, 2, false).unwrap_err();
        assert_eq!(
            ratio.resource_metadata().unwrap().dimension(),
            ResourceDimension::CompressionRatio
        );
    }

    #[test]
    fn ratio_floor_is_inclusive_and_zero_compressed_ignores_it() {
        let limits = OpenLimits {
            compression_ratio: 4,
            compression_ratio_floor_bytes: 64,
            ..OpenLimits::default()
        };
        let mut budget = OpenBudget::new(limits).unwrap();
        budget.preflight_entry(64, 1).unwrap();
        assert_eq!(budget.charge_actual(0, 64, 1, false).unwrap(), 64);
        let above = budget.charge_actual(64, 1, 1, false).unwrap_err();
        assert_eq!(
            above.resource_metadata().unwrap().observed(),
            65,
            "ratio covers the whole entry, not only bytes past the floor"
        );
        let mut budget = OpenBudget::new(limits).unwrap();
        let declared = budget.preflight_entry(65, 1).unwrap_err();
        assert_eq!(
            declared.resource_metadata().unwrap().dimension(),
            ResourceDimension::CompressionRatio
        );
        let zero = budget.preflight_entry(1, 0).unwrap_err();
        assert_eq!(zero.resource_metadata().unwrap().observed(), u64::MAX);
    }

    #[test]
    fn aggregate_actual_is_cumulative_across_entry_reads() {
        let mut budget = OpenBudget::new(OpenLimits {
            aggregate_actual_bytes: 8,
            ..OpenLimits::default()
        })
        .unwrap();
        budget.charge_actual(0, 4, 4, false).unwrap();
        budget.charge_actual(0, 4, 4, false).unwrap();
        let error = budget.charge_actual(0, 1, 1, false).unwrap_err();
        assert_eq!(
            error.resource_metadata().unwrap().dimension(),
            ResourceDimension::AggregateActualBytes
        );
    }

    #[test]
    fn parsed_element_bytes_is_validated_on_its_own() {
        assert_eq!(OpenLimits::default().parsed_element_bytes, 1024 * MIB);
        assert_eq!(
            OpenLimits::hard_ceiling().parsed_element_bytes,
            4 * 1024 * MIB
        );
        let ceiling = OpenLimits {
            parsed_element_bytes: 4 * 1024 * MIB,
            ..OpenLimits::default()
        };
        assert_eq!(ceiling.validate_for(Trust::Untrusted).unwrap(), ceiling);
        for value in [0, 4 * 1024 * MIB + 1] {
            let error = OpenLimits {
                parsed_element_bytes: value,
                ..OpenLimits::default()
            }
            .validate_for(Trust::Untrusted)
            .unwrap_err();
            let metadata = error.resource_metadata().copied().unwrap();
            assert_eq!(metadata.category(), ResourceCategory::Xml);
            assert_eq!(metadata.dimension(), ResourceDimension::RetainedBytes);
            assert_eq!(metadata.limit(), 4 * 1024 * MIB);
            assert_eq!(metadata.stage(), Some(ResourceStage::Validate));
        }
    }

    #[test]
    fn zero_compressed_entry_rejected_when_ratio_unlimited() {
        let trusted = OpenLimits::for_trust(Trust::Trusted);
        let mut budget = OpenBudget::new_for(trusted, Trust::Trusted).unwrap();
        let declared = budget.preflight_entry(7, 0).unwrap_err();
        assert!(declared.resource_metadata().is_none());
        assert_eq!(
            declared.to_string(),
            "ZIP error: archive entry declares 7 bytes but holds no compressed data"
        );
        let actual = budget.charge_actual(0, 3, 0, true).unwrap_err();
        assert_eq!(
            actual.to_string(),
            "ZIP error: archive entry declares 3 bytes but holds no compressed data"
        );
        budget.preflight_entry(0, 0).unwrap();

        // A finite ratio keeps the ratio resource error.
        let mut finite = OpenBudget::new_for(
            OpenLimits {
                compression_ratio: 1_000_000,
                ..trusted
            },
            Trust::Trusted,
        )
        .unwrap();
        let error = finite.preflight_entry(7, 0).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.dimension(), ResourceDimension::CompressionRatio);
        assert_eq!(metadata.observed(), u64::MAX);
        let mut untrusted = OpenBudget::new(OpenLimits::default()).unwrap();
        let error = untrusted.preflight_entry(7, 0).unwrap_err();
        assert_eq!(
            error.resource_metadata().unwrap().dimension(),
            ResourceDimension::CompressionRatio
        );
    }

    #[test]
    fn validate_for_trusted_lifts_ceilings_but_keeps_the_floor_of_one() {
        let trusted = OpenLimits::for_trust(Trust::Trusted);
        assert_eq!(trusted.validate_for(Trust::Trusted).unwrap(), trusted);
        assert!(trusted.validate_for(Trust::Untrusted).is_err());
        let any_floor = OpenLimits {
            compression_ratio_floor_bytes: u64::MAX,
            ..trusted
        };
        assert_eq!(any_floor.validate_for(Trust::Trusted).unwrap(), any_floor);
        for (zero, dimension) in [
            (
                OpenLimits {
                    xml_bytes: 0,
                    ..trusted
                },
                ResourceDimension::XmlBytes,
            ),
            (
                OpenLimits {
                    archive_entries: 0,
                    ..trusted
                },
                ResourceDimension::EntryCount,
            ),
        ] {
            let trusted_error = zero.validate_for(Trust::Trusted).unwrap_err();
            let untrusted_error = OpenLimits {
                xml_bytes: zero.xml_bytes.min(OpenLimits::default().xml_bytes),
                archive_entries: zero
                    .archive_entries
                    .min(OpenLimits::default().archive_entries),
                ..OpenLimits::default()
            }
            .validate_for(Trust::Untrusted)
            .unwrap_err();
            assert_eq!(trusted_error.to_string(), untrusted_error.to_string());
            assert_eq!(
                trusted_error.resource_metadata().unwrap().dimension(),
                dimension
            );
        }
        let error = OpenLimits {
            parsed_element_bytes: 0,
            ..trusted
        }
        .validate_for(Trust::Trusted)
        .unwrap_err();
        assert_eq!(
            error.resource_metadata().unwrap().limit(),
            OpenLimits::hard_ceiling().parsed_element_bytes
        );
    }
}
