//! sheetkit-core: Core spreadsheet engine -- reading, writing, and manipulating workbooks.

pub mod cell;
pub(crate) mod cell_ref_shift;
mod cfb_util;
pub mod chart;
pub mod col;
pub mod color;
pub mod comment;
pub mod conditional;
pub mod control;
#[cfg(feature = "encryption")]
pub mod crypt;
pub(crate) mod date_serial;
pub mod defined_names;
pub mod doc_props;
pub mod error;
pub mod formula;
pub mod hyperlink;
pub mod image;
pub mod merge;
pub mod numfmt;
pub mod output;
pub mod page_layout;
pub mod pivot;
pub mod protection;
pub mod raw_transfer;
pub mod raw_transfer_v2;
pub mod raw_transfer_write;
pub mod render;
pub mod resource;
pub mod rich_text;
pub mod row;
pub mod save;
pub mod shape;
pub mod sheet;
pub mod slicer;
pub mod sparkline;
pub mod sst;
pub mod stream;
pub mod stream_reader;
pub mod style;
pub mod table;
#[cfg(test)]
mod test_clock;
#[cfg(test)]
mod test_random;
pub mod theme;
pub mod threaded_comment;
pub mod traversal;
pub mod trust;
pub mod utils;
pub mod validation;
pub mod vba;
pub mod vml;
pub mod workbook;
pub(crate) mod workbook_paths;

pub use resource::{
    ResourceCategory, ResourceDimension, ResourceLimitError, ResourceOperation, ResourceStage,
};
pub use trust::Trust;
