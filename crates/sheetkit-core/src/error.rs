//! Error types for the SheetKit core library.
//!
//! Provides a comprehensive [`Error`](enum@Error) enum covering all failure modes
//! encountered when reading, writing, and manipulating Excel workbooks.

use std::fmt::{self, Write as _};

use thiserror::Error;

use crate::resource::{ResourceCategory, ResourceLimitError};

/// Maximum number of characters of a caller-supplied value that an error
/// message repeats.
pub const MAX_ECHOED_CHARS: usize = 64;

/// Display adapter for a caller-supplied value repeated in an error message.
///
/// Writes at most [`MAX_ECHOED_CHARS`] characters of the value, escapes
/// control characters as `\u{..}`, and appends `...` when it truncated
/// the value. Error text therefore stays bounded and carries no raw terminal
/// control sequences, whatever the input was.
#[derive(Debug, Clone, Copy)]
pub struct Echo<'a>(pub &'a str);

impl fmt::Display for Echo<'_> {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        let mut chars = self.0.chars();
        for ch in chars.by_ref().take(MAX_ECHOED_CHARS) {
            if ch.is_control() {
                write!(f, "{}", ch.escape_unicode())?;
            } else {
                f.write_char(ch)?;
            }
        }
        if chars.next().is_some() {
            f.write_str("...")?;
        }
        Ok(())
    }
}

/// The top-level error type for SheetKit.
#[derive(Error, Debug)]
pub enum Error {
    /// A finite resource budget was exhausted.
    #[error("{0}")]
    ResourceLimitExceeded(#[from] ResourceLimitError),

    /// The given string is not a valid A1-style cell reference.
    #[error("invalid cell reference: {0}")]
    InvalidCellReference(String),

    /// The row number is out of the allowed range (1..=1_048_576).
    #[error("invalid row number: {0}")]
    InvalidRowNumber(u32),

    /// The column number is out of the allowed range (1..=16_384).
    #[error("invalid column number: {0}")]
    InvalidColumnNumber(u32),

    /// No sheet with the given name exists in the workbook.
    #[error("sheet '{}' does not exist", Echo(.name))]
    SheetNotFound { name: String },

    /// A sheet with the given name already exists.
    #[error("sheet '{}' already exists", Echo(.name))]
    SheetAlreadyExists { name: String },

    /// The sheet name violates Excel naming rules.
    #[error("invalid sheet name: {0}")]
    InvalidSheetName(String),

    /// An underlying I/O error.
    #[error("I/O error: {0}")]
    Io(#[from] std::io::Error),

    /// An error originating from the ZIP layer.
    #[error("ZIP error: {0}")]
    Zip(String),

    /// An error encountered while parsing XML.
    #[error("XML parse error: {0}")]
    XmlParse(String),

    /// An error encountered while deserializing XML into typed structures.
    #[error("XML deserialization error: {0}")]
    XmlDeserialize(String),

    /// Column width exceeds the allowed maximum (255).
    #[error("column width {width} exceeds maximum {max}")]
    ColumnWidthExceeded { width: f64, max: f64 },

    /// Row height exceeds the allowed maximum (409).
    #[error("row height {height} exceeds maximum {max}")]
    RowHeightExceeded { height: f64, max: f64 },

    /// A cell value exceeds the maximum character limit.
    #[error("cell value too long: {length} characters (max {max})")]
    CellValueTooLong { length: usize, max: usize },

    /// The style ID was not found in the stylesheet.
    #[error("style not found: {id}")]
    StyleNotFound { id: u32 },

    /// Too many cell styles have been registered.
    #[error("cell styles exceeded maximum ({max})")]
    CellStylesExceeded { max: usize },

    /// A row has already been written; rows must be written in ascending order.
    #[error("row {row} has already been written (must write rows in ascending order)")]
    StreamRowAlreadyWritten { row: u32 },

    /// The stream writer has already been finished.
    #[error("stream writer already finished")]
    StreamAlreadyFinished,

    /// A random-access mutation would discard a streamed sheet's row data.
    #[error("cannot mutate streamed sheet '{}' with random-access operations", Echo(.sheet))]
    StreamedSheetMutation { sheet: String },

    /// A streamed numeric or date value is not finite.
    #[error("streamed numeric values must be finite")]
    StreamNonFiniteValue,

    /// Column widths cannot be set after rows have been written.
    #[error("cannot set column width after rows have been written")]
    StreamColumnsAfterRows,

    /// Merge cell ranges overlap.
    #[error(
        "merge cell range '{}' overlaps with existing range '{}'",
        Echo(.new),
        Echo(.existing)
    )]
    MergeCellOverlap { new: String, existing: String },

    /// The specified merge cell range was not found.
    #[error("merge cell range '{}' not found", Echo(.0))]
    MergeCellNotFound(String),

    /// The defined name is invalid.
    #[error("invalid defined name: {0}")]
    InvalidDefinedName(String),

    /// The specified defined name was not found.
    #[error("defined name '{}' not found", Echo(.name))]
    DefinedNameNotFound { name: String },

    /// A circular reference was detected during formula evaluation.
    #[error("circular reference detected at {}", Echo(.cell))]
    CircularReference { cell: String },

    /// The formula references an unknown function.
    #[error("unknown function: {}", Echo(.name))]
    UnknownFunction { name: String },

    /// A function received the wrong number of arguments.
    #[error("function {} expects {expected} arguments, got {got}", Echo(.name))]
    WrongArgCount {
        name: String,
        expected: String,
        got: usize,
    },

    /// A general formula evaluation error.
    #[error("formula evaluation error: {0}")]
    FormulaError(String),

    /// The specified pivot table was not found.
    #[error("pivot table '{}' not found", Echo(.name))]
    PivotTableNotFound { name: String },

    /// A pivot table with the given name already exists.
    #[error("pivot table '{}' already exists", Echo(.name))]
    PivotTableAlreadyExists { name: String },

    /// The specified table was not found.
    #[error("table '{}' not found", Echo(.name))]
    TableNotFound { name: String },

    /// A table with the given name already exists.
    #[error("table '{}' already exists", Echo(.name))]
    TableAlreadyExists { name: String },

    /// The source data range for a pivot table is invalid.
    #[error("invalid source range: {0}")]
    InvalidSourceRange(String),

    /// The specified slicer was not found.
    #[error("slicer '{}' not found", Echo(.name))]
    SlicerNotFound { name: String },

    /// A slicer with the given name already exists.
    #[error("slicer '{}' already exists", Echo(.name))]
    SlicerAlreadyExists { name: String },

    /// The specified column was not found in the table.
    #[error("column '{}' not found in table '{}'", Echo(.column), Echo(.table))]
    TableColumnNotFound { table: String, column: String },

    /// The image format is not supported.
    #[error("unsupported image format: {}", Echo(.format))]
    UnsupportedImageFormat { format: String },

    /// The file is encrypted and requires a password to open.
    #[error("file is encrypted, password required")]
    FileEncrypted,

    /// The provided password is incorrect.
    #[error("incorrect password")]
    IncorrectPassword,

    /// The encryption method is not supported.
    #[error("unsupported encryption method: {0}")]
    UnsupportedEncryption(String),

    /// The outline level exceeds the allowed maximum (7).
    #[error("outline level {level} exceeds maximum {max}")]
    OutlineLevelExceeded { level: u8, max: u8 },

    /// A merge cell reference format is invalid.
    #[error("invalid merge cell reference: {}", Echo(.0))]
    InvalidMergeCellReference(String),

    /// A cell range reference (sqref) is invalid.
    #[error("invalid reference: {}", Echo(.reference))]
    InvalidReference { reference: String },

    /// A function argument or configuration value is invalid.
    #[error("invalid argument: {0}")]
    InvalidArgument(String),

    /// The file extension is not a supported OOXML spreadsheet format.
    #[error("unsupported file extension: {}", Echo(.0))]
    UnsupportedFileExtension(String),

    /// The specified threaded comment was not found.
    #[error("threaded comment '{}' not found", Echo(.id))]
    ThreadedCommentNotFound { id: String },

    /// No chart was found at the specified cell.
    #[error("no chart found at cell '{}' on sheet '{}'", Echo(.cell), Echo(.sheet))]
    ChartNotFound { sheet: String, cell: String },

    /// No picture was found at the specified cell.
    #[error("no picture found at cell '{}' on sheet '{}'", Echo(.cell), Echo(.sheet))]
    PictureNotFound { sheet: String, cell: String },

    /// An internal or otherwise unclassified error.
    #[error("internal error: {0}")]
    Internal(String),
}

impl Error {
    /// Returns a stable machine-readable error code.
    pub const fn code(&self) -> &'static str {
        match self {
            Self::ResourceLimitExceeded(_) => ResourceLimitError::CODE,
            _ => "sheetkit_error",
        }
    }

    /// Returns structured resource metadata when this is a budget error.
    pub const fn resource_metadata(&self) -> Option<&ResourceLimitError> {
        match self {
            Self::ResourceLimitExceeded(metadata) => Some(metadata),
            _ => None,
        }
    }

    /// Returns the closed resource category when this is a budget error.
    pub const fn resource_category(&self) -> Option<ResourceCategory> {
        match self.resource_metadata() {
            Some(metadata) => Some(metadata.category()),
            None => None,
        }
    }
}

/// A convenience alias used throughout the crate.
pub type Result<T> = std::result::Result<T, Error>;

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn resource_limit_metadata_rejects_non_exhaustion() {
        assert!(crate::resource::ResourceLimitError::exceeded(
            crate::resource::ResourceOperation::WorkbookOpen,
            crate::resource::ResourceCategory::Archive,
            crate::resource::ResourceDimension::EntryCount,
            10,
            10,
            Some(crate::resource::ResourceStage::Inspect),
        )
        .is_none());
    }

    #[test]
    fn resource_limit_error_has_stable_bounded_output() {
        let metadata = crate::resource::ResourceLimitError::exceeded(
            crate::resource::ResourceOperation::WorkbookOpen,
            crate::resource::ResourceCategory::Archive,
            crate::resource::ResourceDimension::EntryCount,
            10,
            11,
            Some(crate::resource::ResourceStage::Inspect),
        )
        .unwrap();
        let error = Error::from(metadata);

        assert_eq!(error.code(), "resource_limit_exceeded");
        assert_eq!(
            error.to_string(),
            "resource limit exceeded: operation=workbook_open category=archive \
             dimension=entry_count limit=10 observed=11 stage=inspect"
        );
    }

    #[test]
    fn test_error_display_invalid_cell_reference() {
        let err = Error::InvalidCellReference("XYZ0".to_string());
        assert_eq!(err.to_string(), "invalid cell reference: XYZ0");
    }

    #[test]
    fn test_error_display_sheet_not_found() {
        let err = Error::SheetNotFound {
            name: "Missing".to_string(),
        };
        assert_eq!(err.to_string(), "sheet 'Missing' does not exist");
    }

    #[test]
    fn test_error_display_sheet_already_exists() {
        let err = Error::SheetAlreadyExists {
            name: "Sheet1".to_string(),
        };
        assert_eq!(err.to_string(), "sheet 'Sheet1' already exists");
    }

    #[test]
    fn test_error_display_invalid_sheet_name() {
        let err = Error::InvalidSheetName("bad[name".to_string());
        assert_eq!(err.to_string(), "invalid sheet name: bad[name");
    }

    #[test]
    fn test_error_display_invalid_row_number() {
        let err = Error::InvalidRowNumber(0);
        assert_eq!(err.to_string(), "invalid row number: 0");
    }

    #[test]
    fn test_error_display_invalid_column_number() {
        let err = Error::InvalidColumnNumber(99999);
        assert_eq!(err.to_string(), "invalid column number: 99999");
    }

    #[test]
    fn test_error_display_io() {
        let io_err = std::io::Error::new(std::io::ErrorKind::NotFound, "gone");
        let err = Error::Io(io_err);
        assert_eq!(err.to_string(), "I/O error: gone");
    }

    #[test]
    fn test_error_display_zip() {
        let err = Error::Zip("corrupted archive".to_string());
        assert_eq!(err.to_string(), "ZIP error: corrupted archive");
    }

    #[test]
    fn test_error_display_xml_parse() {
        let err = Error::XmlParse("unexpected EOF".to_string());
        assert_eq!(err.to_string(), "XML parse error: unexpected EOF");
    }

    #[test]
    fn test_error_display_xml_deserialize() {
        let err = Error::XmlDeserialize("missing attribute".to_string());
        assert_eq!(
            err.to_string(),
            "XML deserialization error: missing attribute"
        );
    }

    #[test]
    fn test_error_display_cell_value_too_long() {
        let err = Error::CellValueTooLong {
            length: 40000,
            max: 32767,
        };
        assert_eq!(
            err.to_string(),
            "cell value too long: 40000 characters (max 32767)"
        );
    }

    #[test]
    fn test_error_display_outline_level_exceeded() {
        let err = Error::OutlineLevelExceeded { level: 8, max: 7 };
        assert_eq!(err.to_string(), "outline level 8 exceeds maximum 7");
    }

    #[test]
    fn test_error_display_invalid_merge_cell_reference() {
        let err = Error::InvalidMergeCellReference("bad ref".to_string());
        assert_eq!(err.to_string(), "invalid merge cell reference: bad ref");
    }

    #[test]
    fn test_error_display_unsupported_file_extension() {
        let err = Error::UnsupportedFileExtension("csv".to_string());
        assert_eq!(err.to_string(), "unsupported file extension: csv");
    }

    #[test]
    fn test_error_display_internal() {
        let err = Error::Internal("something went wrong".to_string());
        assert_eq!(err.to_string(), "internal error: something went wrong");
    }

    #[test]
    fn test_from_io_error() {
        let io_err = std::io::Error::new(std::io::ErrorKind::PermissionDenied, "denied");
        let err: Error = io_err.into();
        assert!(matches!(err, Error::Io(_)));
    }

    #[test]
    fn test_error_is_send_and_sync() {
        fn assert_send<T: Send>() {}
        fn assert_sync<T: Sync>() {}
        assert_send::<Error>();
        assert_sync::<Error>();
    }

    #[test]
    fn echo_truncates_long_values_and_escapes_control_characters() {
        let long = "N".repeat(10_000);
        assert_eq!(
            Echo(&long).to_string(),
            format!("{}...", "N".repeat(MAX_ECHOED_CHARS))
        );
        assert_eq!(Echo("short").to_string(), "short");
        assert_eq!(Echo("a\u{1b}[31mb\u{1}").to_string(), "a\\u{1b}[31mb\\u{1}");
    }

    #[test]
    fn caller_values_in_error_messages_are_bounded() {
        let name = "S".repeat(1_000_000);
        let message = Error::SheetNotFound { name: name.clone() }.to_string();
        assert_eq!(
            message,
            format!("sheet '{}...' does not exist", "S".repeat(MAX_ECHOED_CHARS))
        );
        let message = Error::ChartNotFound {
            sheet: name,
            cell: "\u{7}A1".to_string(),
        }
        .to_string();
        assert!(message.len() < 200, "{message}");
        assert!(!message.chars().any(char::is_control), "{message}");
    }
}
