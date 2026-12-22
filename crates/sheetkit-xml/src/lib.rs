//! sheetkit-xml: Low-level XML parsing and serialization for Office Open XML formats.
//!
//! This crate provides Rust structures for OOXML Excel file XML schemas,
//! with serde-based serialization and deserialization via quick-xml.
//!
//! # Modules
//!
//! - [`namespaces`] - OOXML namespace URI constants
//! - [`content_types`] - `[Content_Types].xml` structures
//! - [`relationships`] - Relationships (`.rels`) structures
//! - [`workbook`] - `xl/workbook.xml` structures
//! - [`worksheet`] - `xl/worksheets/sheet*.xml` structures
//! - [`worksheet_capture`] - worksheet content without a typed structure
//! - [`styles`] - `xl/styles.xml` structures
//! - [`shared_strings`] - `xl/sharedStrings.xml` structures
//! - [`raw`] - generic XML fragments and retained part text

pub mod boolean;
pub mod cell_ref;
pub mod chart;
pub mod comments;
pub mod content_types;
pub mod control;
pub mod doc_props;
pub mod drawing;
pub mod element_budget;
pub mod namespace_resolver;
pub mod namespaces;
pub mod pivot_cache;
pub mod pivot_table;
pub mod raw;
pub mod relationships;
mod serde_emulation;
pub mod shared_strings;
pub mod sheet_reader;
pub mod sheet_writer;
pub mod slicer;
pub mod sparkline;
pub mod sst_reader;
pub mod sst_writer;
pub mod styles;
pub mod table;
pub mod theme;
pub mod threaded_comment;
pub mod workbook;
pub mod worksheet;
pub mod worksheet_capture;
pub mod xstring;

/// Canonical SpreadsheetML main namespace, used when a root omits `xmlns`.
pub(crate) fn default_spreadsheet_ml_ns() -> String {
    namespaces::SPREADSHEET_ML.to_string()
}

/// Canonical relationships namespace, used when a root omits `xmlns:r`.
pub(crate) fn default_relationships_ns() -> String {
    namespaces::RELATIONSHIPS.to_string()
}

/// Append the replacement text of an entity or character reference event to
/// `out`.
///
/// Resolves character references and the five predefined XML entities, the
/// same set that `quick_xml::escape::unescape` accepts. Any other entity
/// name and any invalid character reference is an error.
pub(crate) fn push_general_ref(
    out: &mut String,
    reference: &quick_xml::events::BytesRef<'_>,
) -> Result<(), quick_xml::Error> {
    if let Some(ch) = reference.resolve_char_ref()? {
        out.push(ch);
        return Ok(());
    }
    let name: &str = reference;
    match quick_xml::escape::resolve_predefined_entity(name) {
        Some(value) => {
            out.push_str(value);
            Ok(())
        }
        None => Err(quick_xml::escape::EscapeError::UnrecognizedEntity(
            0..name.len(),
            name.to_string(),
        )
        .into()),
    }
}
