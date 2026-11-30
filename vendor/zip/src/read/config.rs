/// Configuration for reading ZIP archives.
#[derive(Debug, Clone, Copy)]
pub struct Config {
    /// An offset into the reader to use to find the start of the archive.
    pub archive_offset: ArchiveOffset,

    /// Maximum number of entries accepted from the central directory.
    ///
    /// `None` disables the limit.
    pub max_entries: Option<u64>,

    /// Maximum number of bytes retained from the ZIP64 extensible data sector.
    ///
    /// `None` is rejected. Values above [`MAX_ZIP64_EXTENSIBLE_DATA_SIZE`]
    /// are also rejected.
    pub max_zip64_extensible_data_size: Option<u64>,

    /// Maximum central-directory size in bytes, checked before any entry is
    /// parsed. Entry names, extra fields and comments are retained in memory,
    /// so this bounds the metadata an archive can make the reader hold.
    ///
    /// `None` disables the limit.
    pub max_central_directory_size: Option<u64>,

    /// Rejects an entry whose local file header disagrees with its central
    /// directory entry, so a reader that trusts either header names every
    /// listed entry the same way and, unless both headers defer them to a
    /// data descriptor, reads the same CRC-32 and sizes. The data descriptor
    /// itself is not compared. Local entries that the central directory does
    /// not list are not inspected; a reader that walks local headers can
    /// still find them.
    ///
    /// When `true`, the local header of every listed entry is read while the
    /// central directory is parsed. Its name, Unicode Path and AES extra
    /// fields, encryption, data descriptor, strong-encryption and UTF-8
    /// flags, compression method, CRC-32 and sizes must match the central
    /// entry, and it may hold at most one ZIP64 extra field. When both
    /// headers set the data descriptor flag, the local header may leave
    /// CRC-32 and sizes zero. A mismatch fails with
    /// [`ZipError::InvalidArchive`](crate::result::ZipError::InvalidArchive).
    ///
    /// Defaults to `false`, which keeps the upstream behavior of trusting the
    /// central directory alone.
    pub enforce_header_consistency: bool,
}

/// Non-overridable maximum retained ZIP64 extensible data sector size.
pub const MAX_ZIP64_EXTENSIBLE_DATA_SIZE: u64 = 1024 * 1024;

impl Default for Config {
    fn default() -> Self {
        Self {
            archive_offset: ArchiveOffset::default(),
            max_entries: None,
            max_zip64_extensible_data_size: Some(MAX_ZIP64_EXTENSIBLE_DATA_SIZE),
            max_central_directory_size: None,
            enforce_header_consistency: false,
        }
    }
}

/// The offset of the start of the archive from the beginning of the reader.
#[derive(Debug, Default, Clone, Copy, PartialEq, Eq, Hash)]
pub enum ArchiveOffset {
    /// Try to detect the archive offset automatically.
    ///
    /// This will look at the central directory specified by `FromCentralDirectory` for a header.
    /// If missing, this will behave as if `None` were specified.
    #[default]
    Detect,
    /// Use the central directory length and offset to determine the start of the archive.
    #[deprecated(since = "2.3.0", note = "use `Detect` instead")]
    FromCentralDirectory,
    /// Specify a fixed archive offset.
    Known(u64),
}
