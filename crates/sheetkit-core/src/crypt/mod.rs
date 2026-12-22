//! Encryption and decryption support for password-protected Excel files.
//!
//! Excel files can be encrypted using either Standard Encryption (Office 2007,
//! AES-128/192/256-ECB with no integrity check) or Agile Encryption
//! (Office 2010+, AES-CBC with an HMAC over the package). Encrypted files are
//! stored in an OLE/CFB compound file container rather than a plain ZIP
//! archive.
//!
//! This module provides:
//! - CFB container reading and writing
//! - EncryptionInfo parsing (both Standard and Agile formats)
//! - Standard Encryption decryption (read-only)
//! - Agile Encryption decryption and encryption (read/write)

mod agile;
mod cfb_io;
mod standard;
#[cfg(test)]
mod stream_tests;

pub(crate) use agile::AgileEncryptor;
pub use agile::{
    encrypt_package_agile, encrypt_package_agile_with_limits, verify_password_agile,
    verify_password_agile_with_limits, AgileEncryptionInfo, DataIntegrity, KeyData, KeyEncryptor,
};
pub(crate) use cfb_io::write_encrypted_container;
pub use standard::{StandardEncryptionHeader, StandardEncryptionVerifier};

use std::io::{Read, Seek};

use crate::error::{Error, Result};
use crate::resource::{
    ResourceCategory, ResourceDimension, ResourceLimitError, ResourceOperation, ResourceStage,
};
use crate::trust::{bound_violation, Trust, UNLIMITED};

const MIB: u64 = 1024 * 1024;
const GIB: u64 = 1024 * MIB;
const KIB: u64 = 1024;

/// Largest decrypted package a trusted encrypted open keeps in memory;
/// larger packages go to an anonymous temporary file. A trusted encrypted
/// save keeps at most this much of its inner package in memory.
pub(crate) const ENCRYPTED_SPOOL_THRESHOLD: u64 = 256 * MIB;

/// Bytes processed per step of a package stream: sixteen whole segments.
pub(crate) const STREAM_CHUNK: usize = 64 * 1024;

/// The spool threshold in effect: [`ENCRYPTED_SPOOL_THRESHOLD`], or a test
/// override.
pub(crate) fn encrypted_spool_threshold() -> u64 {
    #[cfg(test)]
    if let Some(threshold) = crate::trust::test_support::encrypted_spool_threshold() {
        return threshold;
    }
    ENCRYPTED_SPOOL_THRESHOLD
}

/// Source of EncryptedPackage stream bytes.
pub(crate) trait PackageStream {
    /// Reads the next bytes into `buffer` and returns their count. `Ok(0)`
    /// means the stream ended and passed its end checks; later calls return
    /// `Ok(0)` again.
    fn read_some(&mut self, buffer: &mut [u8]) -> Result<usize>;
}

impl PackageStream for &[u8] {
    fn read_some(&mut self, buffer: &mut [u8]) -> Result<usize> {
        let count = buffer.len().min(self.len());
        let (head, tail) = self.split_at(count);
        buffer[..count].copy_from_slice(head);
        *self = tail;
        Ok(count)
    }
}

/// Fills `buffer` from `stream`; a shorter count means the stream ended.
pub(crate) fn read_full<R: PackageStream + ?Sized>(
    stream: &mut R,
    buffer: &mut [u8],
) -> Result<usize> {
    let mut filled = 0;
    while filled < buffer.len() {
        let read = stream.read_some(&mut buffer[filled..])?;
        if read == 0 {
            break;
        }
        filled += read;
    }
    Ok(filled)
}

/// Reads `stream` to its end and discards the bytes, so that its read
/// errors take precedence over an error found before the end.
pub(crate) fn drain<R: PackageStream + ?Sized>(stream: &mut R) -> Result<()> {
    let mut buffer = vec![0u8; STREAM_CHUNK];
    while stream.read_some(&mut buffer)? != 0 {}
    Ok(())
}

/// Receiver of decrypted package bytes.
pub(crate) trait PlainSink {
    /// Whether the sink can hold a plaintext of `len` bytes.
    fn supports_len(&self, len: u64) -> bool;
    /// Prepares for a plaintext of `len` bytes; called once before writes.
    fn begin(&mut self, len: u64) -> Result<()>;
    /// Appends `bytes`.
    fn write_plain(&mut self, bytes: &[u8]) -> Result<()>;
}

/// In-memory sink. It reserves at most `reserve_limit` bytes up front, the
/// size of input the caller already holds, and otherwise grows by fallible
/// reservation as bytes arrive.
#[derive(Debug, Default)]
pub(crate) struct VecSink {
    bytes: Vec<u8>,
    reserve_limit: u64,
}

impl VecSink {
    pub(crate) fn with_reserve_limit(reserve_limit: u64) -> Self {
        Self {
            bytes: Vec::new(),
            reserve_limit,
        }
    }

    pub(crate) fn into_inner(self) -> Vec<u8> {
        self.bytes
    }
}

fn plaintext_reservation_failed() -> Error {
    Error::Io(std::io::Error::new(
        std::io::ErrorKind::OutOfMemory,
        "unable to reserve decrypted package buffer",
    ))
}

impl PlainSink for VecSink {
    fn supports_len(&self, len: u64) -> bool {
        usize::try_from(len).is_ok()
    }

    fn begin(&mut self, len: u64) -> Result<()> {
        let reserve = usize::try_from(len.min(self.reserve_limit)).unwrap_or(0);
        self.bytes
            .try_reserve_exact(reserve)
            .map_err(|_| plaintext_reservation_failed())
    }

    fn write_plain(&mut self, bytes: &[u8]) -> Result<()> {
        self.bytes
            .try_reserve(bytes.len())
            .map_err(|_| plaintext_reservation_failed())?;
        self.bytes.extend_from_slice(bytes);
        Ok(())
    }
}

/// Sink writing to an anonymous temporary file, which the system removes
/// when it is closed.
#[derive(Debug)]
pub(crate) struct SpoolSink(pub(crate) std::fs::File);

impl SpoolSink {
    pub(crate) fn new() -> Result<Self> {
        Ok(Self(tempfile::tempfile()?))
    }
}

impl PlainSink for SpoolSink {
    fn supports_len(&self, _len: u64) -> bool {
        true
    }

    fn begin(&mut self, _len: u64) -> Result<()> {
        Ok(())
    }

    fn write_plain(&mut self, bytes: &[u8]) -> Result<()> {
        std::io::Write::write_all(&mut self.0, bytes)?;
        Ok(())
    }
}

/// A decrypted package held in memory or in an anonymous temporary file.
#[derive(Debug)]
pub(crate) enum DecryptedPackage {
    Memory(Vec<u8>),
    Spool(std::fs::File),
}

/// Sink that keeps a plaintext of at most `threshold` declared bytes in
/// memory and spools a larger one.
#[derive(Debug)]
pub(crate) struct PackageSink {
    threshold: u64,
    reserve_limit: u64,
    target: SinkTarget,
}

#[derive(Debug)]
enum SinkTarget {
    Pending,
    Memory(VecSink),
    Spool(SpoolSink),
}

impl PackageSink {
    /// `reserve_limit` bounds the up-front reservation of the memory sink.
    pub(crate) fn new(threshold: u64, reserve_limit: u64) -> Self {
        Self {
            threshold,
            reserve_limit,
            target: SinkTarget::Pending,
        }
    }

    /// The received package; a spool is rewound to its start.
    pub(crate) fn into_package(self) -> Result<DecryptedPackage> {
        match self.target {
            SinkTarget::Pending => Ok(DecryptedPackage::Memory(Vec::new())),
            SinkTarget::Memory(sink) => Ok(DecryptedPackage::Memory(sink.into_inner())),
            SinkTarget::Spool(SpoolSink(mut file)) => {
                file.rewind()?;
                Ok(DecryptedPackage::Spool(file))
            }
        }
    }
}

impl PlainSink for PackageSink {
    fn supports_len(&self, len: u64) -> bool {
        len > self.threshold || usize::try_from(len).is_ok()
    }

    fn begin(&mut self, len: u64) -> Result<()> {
        self.target = if len <= self.threshold {
            let mut sink = VecSink::with_reserve_limit(self.reserve_limit);
            sink.begin(len)?;
            SinkTarget::Memory(sink)
        } else {
            SinkTarget::Spool(SpoolSink::new()?)
        };
        Ok(())
    }

    fn write_plain(&mut self, bytes: &[u8]) -> Result<()> {
        match &mut self.target {
            SinkTarget::Pending => Err(Error::Internal(
                "decrypted package written before its size was known".to_string(),
            )),
            SinkTarget::Memory(sink) => sink.write_plain(bytes),
            SinkTarget::Spool(sink) => sink.write_plain(bytes),
        }
    }
}

/// Finite limits for one encrypted-container operation.
///
/// Defaults admit 128 MiB CFB/package inputs, 256 named streams, 512 MiB of
/// declared stream data, 128 MiB of required stream reads, one million KDF
/// iterations per pass, and three million aggregate KDF iterations.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct CryptLimits {
    /// Maximum bytes in the outer CFB input.
    pub outer_cfb_bytes: u64,
    /// Maximum number of named streams in the CFB directory.
    pub named_stream_count: u64,
    /// Maximum aggregate declared bytes across named CFB streams.
    pub named_stream_declared_bytes: u64,
    /// Maximum aggregate bytes read from required named CFB streams.
    pub named_stream_read_bytes: u64,
    /// Maximum declared and actual bytes in `/EncryptedPackage`.
    pub encrypted_package_bytes: u64,
    /// Maximum Agile KDF iterations in one password-derived pass.
    pub kdf_iterations: u64,
    /// Maximum aggregate password-derived hash iterations.
    pub kdf_work: u64,
}

impl Default for CryptLimits {
    fn default() -> Self {
        Self::for_trust(Trust::Untrusted)
    }
}

impl CryptLimits {
    /// Limits selected by `trust` when nothing is set explicitly. Untrusted
    /// returns the finite defaults; Trusted lifts every limit, including
    /// the KDF iteration counts.
    pub const fn for_trust(trust: Trust) -> Self {
        match trust {
            Trust::Untrusted => Self {
                outer_cfb_bytes: 128 * MIB,
                named_stream_count: 256,
                named_stream_declared_bytes: 512 * MIB,
                named_stream_read_bytes: 128 * MIB,
                encrypted_package_bytes: 128 * MIB,
                kdf_iterations: 1_000_000,
                kdf_work: 3_000_000,
            },
            Trust::Trusted => Self {
                outer_cfb_bytes: UNLIMITED,
                named_stream_count: UNLIMITED,
                named_stream_declared_bytes: UNLIMITED,
                named_stream_read_bytes: UNLIMITED,
                encrypted_package_bytes: UNLIMITED,
                kdf_iterations: UNLIMITED,
                kdf_work: UNLIMITED,
            },
        }
    }

    /// Largest supported finite values. These ceilings cannot be disabled.
    ///
    /// The ceilings are 2 GiB outer/read/package bytes, 65,536 streams, 4 GiB
    /// declared bytes, ten million iterations per pass, and thirty million
    /// aggregate KDF iterations.
    pub const fn hard_ceiling() -> Self {
        Self {
            outer_cfb_bytes: 2 * GIB,
            named_stream_count: 65_536,
            named_stream_declared_bytes: 4 * GIB,
            named_stream_read_bytes: 2 * GIB,
            encrypted_package_bytes: 2 * GIB,
            kdf_iterations: 10_000_000,
            kdf_work: 30_000_000,
        }
    }

    /// Validates explicit limits for `trust`: Untrusted accepts each value
    /// in `1..=` its hard ceiling, Trusted any value of at least 1. Errors
    /// carry `operation`.
    pub(crate) fn validate_for(self, operation: ResourceOperation, trust: Trust) -> Result<Self> {
        let ceiling = Self::hard_ceiling();
        for (category, dimension, value, maximum) in [
            (
                ResourceCategory::Container,
                ResourceDimension::InputBytes,
                self.outer_cfb_bytes,
                ceiling.outer_cfb_bytes,
            ),
            (
                ResourceCategory::Container,
                ResourceDimension::StreamCount,
                self.named_stream_count,
                ceiling.named_stream_count,
            ),
            (
                ResourceCategory::Container,
                ResourceDimension::AggregateDeclaredBytes,
                self.named_stream_declared_bytes,
                ceiling.named_stream_declared_bytes,
            ),
            (
                ResourceCategory::Container,
                ResourceDimension::AggregateActualBytes,
                self.named_stream_read_bytes,
                ceiling.named_stream_read_bytes,
            ),
            (
                ResourceCategory::Encryption,
                ResourceDimension::InputBytes,
                self.encrypted_package_bytes,
                ceiling.encrypted_package_bytes,
            ),
            (
                ResourceCategory::Encryption,
                ResourceDimension::IterationCount,
                self.kdf_iterations,
                ceiling.kdf_iterations,
            ),
            (
                ResourceCategory::Encryption,
                ResourceDimension::OperationCount,
                self.kdf_work,
                ceiling.kdf_work,
            ),
        ] {
            if let Some((limit, observed)) = bound_violation(trust, value, maximum, UNLIMITED) {
                return Err(limit_error(
                    operation,
                    category,
                    dimension,
                    limit,
                    observed,
                    ResourceStage::Validate,
                ));
            }
        }
        Ok(self)
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct EncryptionInfoLimits {
    pub(crate) input_bytes: u64,
    pub(crate) element_count: u64,
    pub(crate) decoded_attribute_bytes: u64,
}

impl Default for EncryptionInfoLimits {
    fn default() -> Self {
        Self {
            input_bytes: MIB,
            element_count: 256,
            decoded_attribute_bytes: 64 * KIB,
        }
    }
}

impl EncryptionInfoLimits {
    fn validate(self) -> Result<Self> {
        let ceiling = Self::default();
        for (dimension, value, maximum) in [
            (
                ResourceDimension::InputBytes,
                self.input_bytes,
                ceiling.input_bytes,
            ),
            (
                ResourceDimension::NodeCount,
                self.element_count,
                ceiling.element_count,
            ),
            (
                ResourceDimension::RetainedBytes,
                self.decoded_attribute_bytes,
                ceiling.decoded_attribute_bytes,
            ),
        ] {
            if value == 0 || value > maximum {
                return Err(limit_error(
                    ResourceOperation::Decrypt,
                    ResourceCategory::Encryption,
                    dimension,
                    maximum,
                    value.max(maximum.saturating_add(1)),
                    ResourceStage::Validate,
                ));
            }
        }
        Ok(self)
    }
}

pub(crate) struct EncryptionInfoBudget {
    limits: EncryptionInfoLimits,
    elements: u64,
    decoded_attribute_bytes: u64,
}

impl EncryptionInfoBudget {
    fn new(limits: EncryptionInfoLimits) -> Result<Self> {
        Ok(Self {
            limits: limits.validate()?,
            elements: 0,
            decoded_attribute_bytes: 0,
        })
    }

    fn check_input(&self, observed: u64) -> Result<()> {
        self.check(
            ResourceDimension::InputBytes,
            self.limits.input_bytes,
            observed,
            ResourceStage::Inspect,
        )
    }

    pub(crate) fn charge_element(&mut self) -> Result<()> {
        let observed = self.elements.saturating_add(1);
        self.check(
            ResourceDimension::NodeCount,
            self.limits.element_count,
            observed,
            ResourceStage::Parse,
        )?;
        self.elements = observed;
        Ok(())
    }

    pub(crate) fn reserve_decoded_attributes(&mut self, amount: u64) -> Result<()> {
        let observed = self.decoded_attribute_bytes.saturating_add(amount);
        self.check(
            ResourceDimension::RetainedBytes,
            self.limits.decoded_attribute_bytes,
            observed,
            ResourceStage::Decode,
        )?;
        self.decoded_attribute_bytes = observed;
        Ok(())
    }

    fn check(
        &self,
        dimension: ResourceDimension,
        limit: u64,
        observed: u64,
        stage: ResourceStage,
    ) -> Result<()> {
        if observed > limit {
            return Err(limit_error(
                ResourceOperation::Decrypt,
                ResourceCategory::Encryption,
                dimension,
                limit,
                observed,
                stage,
            ));
        }
        Ok(())
    }
}

pub(crate) struct CryptBudget {
    operation: ResourceOperation,
    limits: CryptLimits,
    stream_read_bytes: u64,
    kdf_work: u64,
}

impl CryptBudget {
    pub(crate) fn new(operation: ResourceOperation, limits: CryptLimits) -> Result<Self> {
        Self::new_for(operation, limits, Trust::Untrusted)
    }

    /// Creates a budget whose limits are validated for `trust`.
    pub(crate) fn new_for(
        operation: ResourceOperation,
        limits: CryptLimits,
        trust: Trust,
    ) -> Result<Self> {
        Ok(Self {
            operation,
            limits: limits.validate_for(operation, trust)?,
            stream_read_bytes: 0,
            kdf_work: 0,
        })
    }

    pub(crate) fn check_outer_cfb(&self, observed: u64) -> Result<()> {
        self.check(
            ResourceCategory::Container,
            ResourceDimension::InputBytes,
            self.limits.outer_cfb_bytes,
            observed,
            ResourceStage::Inspect,
        )
    }

    pub(crate) fn check_encryption_info_input(&self, observed: u64) -> Result<()> {
        self.check(
            ResourceCategory::Encryption,
            ResourceDimension::InputBytes,
            EncryptionInfoLimits::default().input_bytes,
            observed,
            ResourceStage::Inspect,
        )
    }

    pub(crate) fn check_stream_count(&self, observed: u64) -> Result<()> {
        self.check(
            ResourceCategory::Container,
            ResourceDimension::StreamCount,
            self.limits.named_stream_count,
            observed,
            ResourceStage::Inspect,
        )
    }

    pub(crate) fn check_stream_declared(&self, observed: u64) -> Result<()> {
        self.check(
            ResourceCategory::Container,
            ResourceDimension::AggregateDeclaredBytes,
            self.limits.named_stream_declared_bytes,
            observed,
            ResourceStage::Inspect,
        )
    }

    pub(crate) fn check_encrypted_package(&self, observed: u64) -> Result<()> {
        self.check(
            ResourceCategory::Encryption,
            ResourceDimension::InputBytes,
            self.limits.encrypted_package_bytes,
            observed,
            ResourceStage::Inspect,
        )
    }

    pub(crate) fn remaining_stream_read(&self) -> u64 {
        self.limits
            .named_stream_read_bytes
            .saturating_sub(self.stream_read_bytes)
    }

    pub(crate) fn charge_stream_read(&mut self, amount: u64) -> Result<()> {
        let observed = self.stream_read_bytes.saturating_add(amount);
        self.check(
            ResourceCategory::Container,
            ResourceDimension::AggregateActualBytes,
            self.limits.named_stream_read_bytes,
            observed,
            ResourceStage::Read,
        )?;
        self.stream_read_bytes = observed;
        Ok(())
    }

    pub(crate) fn reserve_kdf(&mut self, iterations: u64, passes: u64) -> Result<()> {
        self.check(
            ResourceCategory::Encryption,
            ResourceDimension::IterationCount,
            self.limits.kdf_iterations,
            iterations,
            ResourceStage::Inspect,
        )?;
        let work = iterations.saturating_mul(passes);
        let observed = self.kdf_work.saturating_add(work);
        self.check(
            ResourceCategory::Encryption,
            ResourceDimension::OperationCount,
            self.limits.kdf_work,
            observed,
            ResourceStage::Inspect,
        )?;
        self.kdf_work = observed;
        Ok(())
    }

    fn check(
        &self,
        category: ResourceCategory,
        dimension: ResourceDimension,
        limit: u64,
        observed: u64,
        stage: ResourceStage,
    ) -> Result<()> {
        if observed > limit {
            return Err(limit_error(
                self.operation,
                category,
                dimension,
                limit,
                observed,
                stage,
            ));
        }
        Ok(())
    }
}

/// Checks the outer CFB size `observed` against `limits`, validated for
/// `trust`. Returns the outer CFB byte limit.
pub(crate) fn validate_decrypt_outer_cfb_for(
    limits: CryptLimits,
    observed: u64,
    trust: Trust,
) -> Result<u64> {
    let budget = CryptBudget::new_for(ResourceOperation::Decrypt, limits, trust)?;
    budget.check_outer_cfb(observed)?;
    Ok(limits.outer_cfb_bytes)
}

fn limit_error(
    operation: ResourceOperation,
    category: ResourceCategory,
    dimension: ResourceDimension,
    limit: u64,
    observed: u64,
    stage: ResourceStage,
) -> Error {
    match ResourceLimitError::exceeded(operation, category, dimension, limit, observed, Some(stage))
    {
        Some(error) => error.into(),
        None => Error::Internal("invalid crypt resource-limit state".to_string()),
    }
}

/// CFB magic bytes: `D0 CF 11 E0 A1 B1 1A E1`.
const CFB_MAGIC: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

/// ZIP magic bytes: `PK\x03\x04`.
const ZIP_MAGIC: [u8; 4] = [0x50, 0x4B, 0x03, 0x04];

/// Determines the container format of a file from its leading bytes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ContainerFormat {
    /// Standard ZIP archive (unencrypted `.xlsx`).
    Zip,
    /// OLE/CFB compound file (encrypted `.xlsx`).
    Cfb,
}

/// Identifies the container format by inspecting magic bytes.
pub fn detect_container_format(data: &[u8]) -> Result<ContainerFormat> {
    if data.len() >= 4 && data[..4] == ZIP_MAGIC {
        return Ok(ContainerFormat::Zip);
    }
    if data.len() >= 8 && data[..8] == CFB_MAGIC {
        return Ok(ContainerFormat::Cfb);
    }
    Err(Error::Internal(
        "file is neither a ZIP archive nor an OLE/CFB container".to_string(),
    ))
}

/// Encryption type detected from the EncryptionInfo stream.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum EncryptionType {
    /// Standard Encryption (Office 2007): AES-128, AES-192, or AES-256 in ECB
    /// mode with SHA-1 key derivation. The format has no integrity check, so
    /// a package modified in transit or storage decrypts without error.
    Standard,
    /// Agile Encryption (Office 2010+): AES-CBC with SHA-1/SHA-2 key
    /// derivation (SheetKit writes AES-256 and SHA-512). The package HMAC is
    /// verified before any decrypted byte is parsed.
    Agile,
}

/// Parsed encryption information from the EncryptionInfo stream.
///
/// Raw EncryptionInfo parsing is intentionally not a public entry point:
///
/// ```compile_fail
/// use sheetkit_core::crypt::parse_encryption_info;
/// ```
#[derive(Debug)]
pub(crate) enum EncryptionInfo {
    /// Standard Encryption metadata.
    Standard(StandardEncryptionHeader, StandardEncryptionVerifier),
    /// Agile Encryption metadata.
    Agile(AgileEncryptionInfo),
}

fn parse_encryption_info(data: &[u8]) -> Result<EncryptionInfo> {
    parse_encryption_info_with_limits(data, EncryptionInfoLimits::default())
}

fn parse_encryption_info_with_limits(
    data: &[u8],
    limits: EncryptionInfoLimits,
) -> Result<EncryptionInfo> {
    let mut budget = EncryptionInfoBudget::new(limits)?;
    budget.check_input(data.len() as u64)?;
    if data.len() < 8 {
        return Err(Error::Internal(
            "EncryptionInfo stream is too short".to_string(),
        ));
    }

    let version_major = u16::from_le_bytes([data[0], data[1]]);
    let version_minor = u16::from_le_bytes([data[2], data[3]]);

    match (version_major, version_minor) {
        // MS-OFFCRYPTO 2.3.4.5: vMajor is 2, 3, or 4 and vMinor is 2.
        (2..=4, 2) => {
            // Standard Encryption: skip 8-byte header (version + flags)
            let (header, verifier) = standard::parse_standard_encryption_info(&data[8..])?;
            Ok(EncryptionInfo::Standard(header, verifier))
        }
        (4, 4) => {
            // Agile Encryption: skip 8-byte header, rest is XML
            let info = agile::parse_agile_encryption_info_with_budget(&data[8..], &mut budget)?;
            Ok(EncryptionInfo::Agile(info))
        }
        _ => Err(Error::UnsupportedEncryption(format!(
            "version {version_major}.{version_minor}"
        ))),
    }
}

/// Read the EncryptionInfo and EncryptedPackage streams from a CFB container,
/// verify the password, decrypt the package, and return the raw ZIP bytes.
///
/// Standard Encryption is accepted, and it is unauthenticated: see
/// [`EncryptionType::Standard`]. Set `require_authenticated_encryption` in
/// [`OpenOptions`](crate::workbook::OpenOptions) on workbook opens to
/// reject it.
pub fn decrypt_xlsx(data: &[u8], password: &str) -> Result<Vec<u8>> {
    decrypt_xlsx_with_limits(data, password, CryptLimits::default())
}

/// Decrypt an encrypted Office container using explicit finite limits.
/// Standard Encryption is accepted as in [`decrypt_xlsx`].
pub fn decrypt_xlsx_with_limits(
    data: &[u8],
    password: &str,
    limits: CryptLimits,
) -> Result<Vec<u8>> {
    decrypt_xlsx_with_policy(data, password, limits, false).map(|(zip, _)| zip)
}

/// Decrypt an encrypted Office container and report its scheme.
///
/// When `require_authenticated_encryption` is true, Standard Encryption is
/// rejected with [`Error::UnsupportedEncryption`] right after the
/// EncryptionInfo stream is parsed, before any password derivation.
pub(crate) fn decrypt_xlsx_with_policy(
    data: &[u8],
    password: &str,
    limits: CryptLimits,
    require_authenticated_encryption: bool,
) -> Result<(Vec<u8>, EncryptionType)> {
    decrypt_xlsx_with_policy_for(
        data,
        password,
        limits,
        require_authenticated_encryption,
        Trust::Untrusted,
    )
}

/// [`decrypt_xlsx_with_policy`] with `limits` validated for `trust`.
pub(crate) fn decrypt_xlsx_with_policy_for(
    data: &[u8],
    password: &str,
    limits: CryptLimits,
    require_authenticated_encryption: bool,
    trust: Trust,
) -> Result<(Vec<u8>, EncryptionType)> {
    let mut budget = CryptBudget::new_for(ResourceOperation::Decrypt, limits, trust)?;
    let container = cfb_io::CfbReader::open_slice(data, &budget)?;
    let mut sink = VecSink::with_reserve_limit(data.len() as u64);
    let encryption_type = decrypt_container(
        container,
        &mut budget,
        password,
        require_authenticated_encryption,
        &mut sink,
    )?;
    Ok((sink.into_inner(), encryption_type))
}

/// Decrypts the in-memory container `data` like
/// [`decrypt_xlsx_with_policy_for`]. A package whose declared size is
/// above the spool threshold is written to an anonymous temporary file.
pub(crate) fn decrypt_slice_spooled_for(
    data: &[u8],
    password: &str,
    limits: CryptLimits,
    require_authenticated_encryption: bool,
    trust: Trust,
) -> Result<(DecryptedPackage, EncryptionType)> {
    let mut budget = CryptBudget::new_for(ResourceOperation::Decrypt, limits, trust)?;
    let container = cfb_io::CfbReader::open_slice(data, &budget)?;
    let mut sink = PackageSink::new(encrypted_spool_threshold(), data.len() as u64);
    let encryption_type = decrypt_container(
        container,
        &mut budget,
        password,
        require_authenticated_encryption,
        &mut sink,
    )?;
    Ok((sink.into_package()?, encryption_type))
}

/// Decrypts the container file `file` like [`decrypt_slice_spooled_for`],
/// reading the container in place instead of loading it.
pub(crate) fn decrypt_file_spooled_for(
    file: std::fs::File,
    password: &str,
    limits: CryptLimits,
    require_authenticated_encryption: bool,
    trust: Trust,
) -> Result<(DecryptedPackage, EncryptionType)> {
    let mut budget = CryptBudget::new_for(ResourceOperation::Decrypt, limits, trust)?;
    let file_len = file.metadata()?.len();
    let container = cfb_io::CfbReader::open_file(file, &budget)?;
    let mut sink = PackageSink::new(encrypted_spool_threshold(), file_len);
    let encryption_type = decrypt_container(
        container,
        &mut budget,
        password,
        require_authenticated_encryption,
        &mut sink,
    )?;
    Ok((sink.into_package()?, encryption_type))
}

/// Verifies the password, then streams the EncryptedPackage of `container`
/// through decryption into `sink`. On error the sink may hold plaintext
/// and must be discarded.
fn decrypt_container<F: Read + Seek, S: PlainSink + ?Sized>(
    mut container: cfb_io::CfbReader<F>,
    budget: &mut CryptBudget,
    password: &str,
    require_authenticated_encryption: bool,
    sink: &mut S,
) -> Result<EncryptionType> {
    let info_data = container.read_encryption_info(budget)?;
    let info = parse_encryption_info(&info_data)?;

    match info {
        EncryptionInfo::Standard(header, verifier) => {
            if require_authenticated_encryption {
                return Err(Error::UnsupportedEncryption(
                    UNAUTHENTICATED_STANDARD_REJECTED.to_string(),
                ));
            }
            budget.reserve_kdf(50_000, 1)?;
            let key = standard::verify_password_standard(password, &header, &verifier)?;
            let (mut stream, stream_len) = container.encrypted_package_reader(budget)?;
            standard::decrypt_stream_standard(&mut stream, stream_len, &key, sink)?;
            Ok(EncryptionType::Standard)
        }
        EncryptionInfo::Agile(info) => {
            let encryptor = info
                .key_encryptors
                .iter()
                .find(|encryptor| agile::validate_password_encryptor(encryptor).is_ok())
                .ok_or_else(|| {
                    Error::UnsupportedEncryption("no usable password key encryptor".to_string())
                })?;
            let unwrapped =
                agile::unwrap_secret_key_agile_with_budget(password, encryptor, budget)?;
            let secret_key = agile::package_key(&unwrapped, &info.key_data)?;
            let (mut stream, stream_len) = container.encrypted_package_reader(budget)?;
            agile::decrypt_stream_agile(
                &mut stream,
                stream_len,
                &secret_key,
                &info.key_data,
                &info.data_integrity,
                sink,
            )?;
            Ok(EncryptionType::Agile)
        }
    }
}

/// Detail of the error returned when Standard Encryption is refused.
const UNAUTHENTICATED_STANDARD_REJECTED: &str =
    "Standard Encryption has no integrity check and authenticated encryption is required";

/// Encrypt a ZIP buffer with a password and write it as a CFB container.
/// Returns the CFB container bytes.
pub fn encrypt_xlsx(zip_data: &[u8], password: &str) -> Result<Vec<u8>> {
    encrypt_xlsx_with_limits(zip_data, password, CryptLimits::default())
}

/// Encrypt ZIP bytes into an Office container using explicit finite limits.
pub fn encrypt_xlsx_with_limits(
    zip_data: &[u8],
    password: &str,
    limits: CryptLimits,
) -> Result<Vec<u8>> {
    encrypt_xlsx_for(zip_data, password, limits, Trust::Untrusted)
}

/// [`encrypt_xlsx_with_limits`] with `limits` validated for `trust`.
pub(crate) fn encrypt_xlsx_for(
    zip_data: &[u8],
    password: &str,
    limits: CryptLimits,
    trust: Trust,
) -> Result<Vec<u8>> {
    let package_len = zip_data.len() as u64;
    let encryptor = prepare_encryption_for(password, limits, trust, package_len)?;
    let container = cfb_io::write_encrypted_container(
        std::io::Cursor::new(Vec::new()),
        &encryptor,
        zip_data,
        package_len,
    )?;
    Ok(container.into_inner())
}

/// Validates `limits` for `trust`, checks a package of `package_len` bytes
/// and its EncryptedPackage stream against them, and derives the keys of
/// a new Agile encryption.
pub(crate) fn prepare_encryption_for(
    password: &str,
    limits: CryptLimits,
    trust: Trust,
    package_len: u64,
) -> Result<AgileEncryptor> {
    let mut budget = CryptBudget::new_for(ResourceOperation::Encrypt, limits, trust)?;
    budget.check_encrypted_package(package_len)?;
    let encryptor = AgileEncryptor::new(password, &mut budget)?;
    let encrypted_len = agile::encrypted_package_len(package_len).unwrap_or(u64::MAX);
    budget.check_encrypted_package(encrypted_len)?;
    Ok(encryptor)
}

/// Block key constants used in Agile Encryption key derivation.
pub mod block_keys {
    /// Block key for deriving the secret key decryption key.
    pub const KEY_VALUE: &[u8] = &[0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6];
    /// Block key for deriving the verifier hash input decryption key.
    pub const VERIFIER_HASH_INPUT: &[u8] = &[0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79];
    /// Block key for deriving the verifier hash value decryption key.
    pub const VERIFIER_HASH_VALUE: &[u8] = &[0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e];
    /// Block key for deriving the HMAC key decryption key.
    pub const HMAC_KEY: &[u8] = &[0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6];
    /// Block key for deriving the HMAC value decryption key.
    pub const HMAC_VALUE: &[u8] = &[0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33];
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_detect_zip_format() {
        let data = [0x50, 0x4B, 0x03, 0x04, 0x00, 0x00, 0x00, 0x00];
        assert_eq!(
            detect_container_format(&data).unwrap(),
            ContainerFormat::Zip
        );
    }

    #[test]
    fn test_detect_cfb_format() {
        let data = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
        assert_eq!(
            detect_container_format(&data).unwrap(),
            ContainerFormat::Cfb
        );
    }

    #[test]
    fn test_detect_unknown_format() {
        let data = [0x00, 0x01, 0x02, 0x03, 0x04, 0x05, 0x06, 0x07];
        assert!(detect_container_format(&data).is_err());
    }

    #[test]
    fn test_parse_encryption_info_too_short() {
        let data = [0x00, 0x01, 0x02];
        assert!(parse_encryption_info(&data).is_err());
    }

    #[test]
    fn test_parse_encryption_info_unsupported_version() {
        // Version 1.0 is not supported
        let data = [0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00];
        let result = parse_encryption_info(&data);
        assert!(result.is_err());
        let err = result.unwrap_err();
        assert!(err.to_string().contains("unsupported encryption method"));
    }

    #[test]
    fn encryption_info_input_limit_accepts_exact_and_rejects_plus_one() {
        let data = [0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00];
        let exact = EncryptionInfoLimits {
            input_bytes: data.len() as u64,
            ..EncryptionInfoLimits::default()
        };
        assert!(parse_encryption_info_with_limits(&data, exact).is_err());

        let rejected = EncryptionInfoLimits {
            input_bytes: data.len() as u64 - 1,
            ..EncryptionInfoLimits::default()
        };
        let error = parse_encryption_info_with_limits(&data, rejected).unwrap_err();
        let metadata = error.resource_metadata().expect("resource metadata");
        assert_eq!(metadata.operation(), ResourceOperation::Decrypt);
        assert_eq!(metadata.category(), ResourceCategory::Encryption);
        assert_eq!(metadata.dimension(), ResourceDimension::InputBytes);
        assert_eq!(metadata.limit(), data.len() as u64 - 1);
        assert_eq!(metadata.observed(), data.len() as u64);
        assert_eq!(metadata.stage(), Some(ResourceStage::Inspect));
    }
}
