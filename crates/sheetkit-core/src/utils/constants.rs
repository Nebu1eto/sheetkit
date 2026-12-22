//! Excel limit constants and default values.
//!
//! These constants mirror the hard limits enforced by Microsoft Excel 2007+
//! (OOXML / `.xlsx` format).

/// Maximum number of columns (XFD = 16 384 = 2^14).
pub const MAX_COLUMNS: u32 = 16_384;

/// Maximum number of rows (1 048 576 = 2^20).
pub const MAX_ROWS: u32 = 1_048_576;

/// Maximum number of cell styles that can be stored in a workbook.
#[deprecated(since = "1.3.0", note = "SheetKit does not use this value")]
pub const MAX_CELL_STYLES: usize = 65_430;

/// Maximum column width in character-width units.
pub const MAX_COLUMN_WIDTH: f64 = 255.0;

/// Maximum row height in points.
pub const MAX_ROW_HEIGHT: f64 = 409.0;

/// Maximum font size in points.
#[deprecated(since = "1.3.0", note = "SheetKit does not use this value")]
pub const MAX_FONT_SIZE: f64 = 409.0;

/// Maximum length (in characters) of a sheet name.
pub const MAX_SHEET_NAME_LENGTH: usize = 31;

/// Maximum length of the text of a single cell, in UTF-16 code units.
pub const MAX_CELL_CHARS: usize = 32_767;

/// Characters that are not allowed in Excel sheet names.
pub const SHEET_NAME_INVALID_CHARS: &[char] = &[':', '\\', '/', '?', '*', '[', ']'];

/// Default column width used when no explicit width is set (character-width units).
#[deprecated(since = "1.3.0", note = "SheetKit does not use this value")]
pub const DEFAULT_COL_WIDTH: f64 = 9.140625;

/// Default row height in points.
pub const DEFAULT_ROW_HEIGHT: f64 = 15.0;

/// Chunk size used by the streaming writer (16 MiB).
#[deprecated(since = "1.3.0", note = "SheetKit does not use this value")]
pub const STREAM_CHUNK_SIZE: usize = 16 * 1024 * 1024;
