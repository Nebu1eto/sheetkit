use super::worksheet_emit::parse_sparklines_from_xml;
use super::*;

mod assemble;
mod aux_parts;
mod core_parts;
mod graph;
mod package;
mod sheets;
mod table_checks;

#[cfg(test)]
pub(super) use core_parts::{
    deserialize_shared_strings_from_bytes, read_shared_strings_part, scan_shared_string_text,
    shared_strings_need_raw_scan,
};
pub(super) use package::reject_compound_file;
pub(crate) use table_checks::validate_materialized_worksheet_table_parts;

/// Settings and bookkeeping that every part family shares while one package
/// opens.
struct OpenContext<'a> {
    options: &'a OpenOptions,
    /// Limits resolved from `options`.
    profile: &'a crate::trust::LimitProfile,
    /// ZIP entries that a typed or raw field owns. The remaining entries are
    /// preserved as unknown or deferred parts.
    known_paths: HashSet<String>,
}

impl Workbook {
    /// Build a Workbook from an already-opened ZIP archive under `profile`,
    /// the limits resolved from `options`.
    pub(super) fn from_archive<A: ArchiveAccess>(
        archive: &mut A,
        options: &OpenOptions,
        profile: &crate::trust::LimitProfile,
    ) -> Result<Self> {
        // List elements of every typed part parsed during this open share one
        // budget bounded by the parsed-element limit.
        let _element_budget = sheetkit_xml::element_budget::ElementBudgetScope::enter_with(
            profile.open.parsed_element_bytes,
            profile.event_buffer,
        );
        let mut context = OpenContext {
            options,
            profile,
            known_paths: HashSet::new(),
        };

        let mut package = package::read_package_parts(archive, &mut context)?;
        let sheets = sheets::read_sheets(archive, &mut context, &package)?;
        let core = core_parts::read_core_parts(archive, &mut context, &mut package)?;
        let mut aux = aux_parts::AuxParts::new(sheets.paths.len());
        let mut graph = graph::GraphParts::default();
        // Auxiliary part parsing: skipped in Lazy/Stream mode.
        if !options.skip_aux_parts() {
            for (sheet_idx, sheet_path) in sheets.paths.iter().enumerate() {
                let Some(rels) = sheets.rels.get(&sheet_idx) else {
                    continue;
                };
                if sheets.kinds[sheet_idx] == SheetKind::Worksheet {
                    aux.load_sheet_notes(archive, &mut context, sheet_idx, sheet_path, rels)?;
                } else {
                    aux.defer_sheet_notes(sheet_path, rels);
                }
                graph.load_sheet_drawing(archive, &mut context, sheet_idx, sheet_path, rels)?;
            }
            graph.load_remaining(archive, &mut context, &package.content_types)?;
            aux.load_document_properties(archive, &mut context, &package.fixed_parts)?;
            aux.load_pivots(archive, &mut context, &package.content_types)?;
            aux.load_slicers(archive, &mut context, &package.content_types)?;
            aux.load_threaded_comments(archive, &mut context, &sheets, &package.workbook_rels)?;
            aux.load_tables(archive, &mut context, &sheets)?;
        }
        let vba_blob = core_parts::read_vba_project(archive, &mut context, &package.workbook_rels)?;
        let unread_paths = (!options.skip_aux_parts()).then(|| aux.deferred_paths.clone());

        let mut workbook = assemble::assemble_workbook(
            archive,
            context,
            assemble::OpenedParts {
                package,
                sheets,
                core,
                aux,
                graph,
                vba_blob,
            },
        )?;
        workbook.file_deferred_parts(unread_paths.as_ref());
        Ok(workbook)
    }
}

/// The error for a part that the package names but does not contain. `owner`
/// is the part that refers to it.
fn missing_part(path: &str, owner: &str) -> Error {
    Error::Zip(format!("missing part '{path}' referenced by '{owner}'"))
}

/// The first relationship of type `rel_type`.
fn find_relationship<'r>(rels: &'r Relationships, rel_type: &str) -> Option<&'r Relationship> {
    rels.relationships
        .iter()
        .find(|relationship| relationship.rel_type == rel_type)
}

/// Paths of the parts that an override gives `content_type`.
fn override_paths<'t>(
    content_types: &'t ContentTypes,
    content_type: &'static str,
) -> impl Iterator<Item = &'t str> {
    content_types
        .overrides
        .iter()
        .filter(move |entry| entry.content_type == content_type)
        .map(|entry| entry.part_name.trim_start_matches('/'))
}
