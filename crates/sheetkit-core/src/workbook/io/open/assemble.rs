//! The last step of an open: keep every unclaimed entry and build the
//! `Workbook`.

use super::aux_parts::AuxParts;
use super::core_parts::CoreParts;
use super::graph::GraphParts;
use super::package::PackageParts;
use super::sheets::SheetParts;
use super::*;
use crate::workbook::aux::{classify_deferred_path, AuxCategory, DeferredAuxParts};

/// ZIP paths with the original bytes.
type RawParts = Vec<(String, Vec<u8>)>;

/// Everything the part families read.
pub(super) struct OpenedParts {
    pub(super) package: PackageParts,
    pub(super) sheets: SheetParts,
    pub(super) core: CoreParts,
    pub(super) aux: AuxParts,
    pub(super) graph: GraphParts,
    pub(super) vba_blob: Option<Vec<u8>>,
}

/// Preserve the entries that no family claimed and build the workbook. The
/// caller sets the package source and the encryption type.
pub(super) fn assemble_workbook<A: ArchiveAccess>(
    archive: &mut A,
    context: OpenContext<'_>,
    parts: OpenedParts,
) -> Result<Workbook> {
    let (mut unknown_parts, mut deferred_parts) =
        read_unclaimed_entries(archive, &context, &parts)?;
    if let Some(error) = archive.pending_error() {
        return Err(error);
    }
    // Parts whose decode failures are tolerated still charged the budget.
    check_element_budget()?;

    let OpenContext {
        options, profile, ..
    } = context;
    let OpenedParts {
        package,
        sheets,
        core,
        mut aux,
        graph,
        vba_blob,
    } = parts;
    for (path, bytes) in take_ambiguous_vml(&sheets, &mut aux, &mut unknown_parts) {
        if classify_deferred_path(&path) == Some(AuxCategory::Vml) {
            deferred_parts.insert(path, bytes);
        } else {
            unknown_parts.push((path, bytes));
        }
    }
    let sheet_count = sheets.worksheets.len();
    let sheet_name_index = sheets
        .worksheets
        .iter()
        .enumerate()
        .map(|(index, (name, _))| (name.clone(), index))
        .collect();
    let skip_aux = options.skip_aux_parts();
    // Only a worksheet that was parsed now had its sparklines read. An opaque
    // sheet has none to read later.
    let sheet_sparklines_hydrated = sheets
        .kinds
        .iter()
        .zip(&sheets.materialized)
        .map(|(kind, is_parsed)| (!skip_aux && *is_parsed) || *kind != SheetKind::Worksheet)
        .collect();

    Ok(Workbook {
        format: package.format,
        content_types: package.content_types,
        package_rels: package.package_rels,
        workbook_xml_baseline: Some(package.workbook_xml.clone()),
        workbook_xml: package.workbook_xml,
        raw_workbook_xml: Some(package.raw_workbook_xml),
        workbook_rels: package.workbook_rels,
        worksheets: sheets.worksheets,
        sheet_paths: sheets.paths,
        sheet_kinds: sheets.kinds,
        stylesheet: core.stylesheet.into(),
        sst_runtime: core.sst_runtime,
        sheet_comments: aux.comments,
        charts: Vec::new(),
        raw_charts: graph.raw_charts,
        drawings: graph.drawings,
        raw_graph_parts: graph.raw_graph_parts,
        dirty_graph_parts: HashSet::new(),
        images: graph.images,
        part_numbers: HashMap::new(),
        worksheet_drawings: graph.worksheet_drawings,
        worksheet_rels: sheets.rels.into(),
        drawing_rels: graph.drawing_rels,
        core_properties: aux.core_properties,
        app_properties: aux.app_properties,
        custom_properties: aux.custom_properties,
        raw_doc_props: aux.raw_doc_props,
        dirty_doc_props: HashSet::new(),
        pivot_tables: aux.pivot_tables,
        pivot_cache_defs: aux.pivot_cache_defs,
        pivot_cache_records: aux.pivot_cache_records,
        theme_xml: core.theme_xml,
        theme_colors: core.theme_colors,
        sheet_name_index,
        sheet_sparklines: sheets.sparklines,
        sheet_sparklines_hydrated,
        sheet_vml: aux.vml.into(),
        unknown_parts,
        deferred_parts,
        vba_blob,
        tables: aux.tables,
        // Every opened sheet starts clean. A later owner mutation marks only
        // its sheet dirty.
        sheet_dirty: vec![false; sheet_count],
        sheet_included: sheets.included,
        // Rows beyond the limit are read when the sheet is changed.
        sheet_materialized: match options.sheet_rows {
            Some(_) => vec![false; sheet_count],
            None => sheets.materialized,
        },
        sheet_package_backed: vec![true; sheet_count],
        raw_sheet_xml: vec![None; sheet_count],
        slicer_defs: aux.slicer_defs,
        slicer_caches: aux.slicer_caches,
        sheet_threaded_comments: aux.threaded_comments,
        person_list: aux.person_list,
        sheet_form_controls: vec![vec![]; sheet_count],
        sheet_controls_dirty: vec![false; sheet_count],
        streamed_sheets: HashMap::new(),
        shared_formulas: Default::default(),
        array_ranges: Default::default(),
        package_source: None,
        read_mode: options.read_mode,
        sheet_rows_limit: options.sheet_rows,
        date_interpretation: options.date_interpretation,
        #[cfg(feature = "encryption")]
        encryption_type: None,
        limit_request: crate::trust::LimitRequest::from_options(options),
        limits: *profile,
    })
}

/// Read every ZIP entry that no part family claimed. Auxiliary parts that
/// were skipped or unreadable become deferred parts, indexed by type; all
/// other entries become unknown parts, preserved for round-trip.
fn read_unclaimed_entries<A: ArchiveAccess>(
    archive: &mut A,
    context: &OpenContext<'_>,
    parts: &OpenedParts,
) -> Result<(RawParts, DeferredAuxParts)> {
    let skip_aux = context.options.skip_aux_parts();
    let mut unknown_parts = RawParts::new();
    let mut deferred_parts = DeferredAuxParts::new();
    for name in archive.entry_names() {
        if context.known_paths.contains(&name) {
            continue;
        }
        // Every remaining entry is preserved, so a corrupt one must fail the
        // open instead of disappearing on the next save.
        let bytes = read_bytes_part(archive, &name)?;
        // A fixed part left unread here (document properties in Lazy mode)
        // is kept under its canonical name, the name that hydration looks up
        // and that saves write.
        let name = parts
            .package
            .fixed_parts
            .canonical(&name)
            .map_or(name, str::to_string);
        if (skip_aux || parts.aux.deferred_paths.contains(&name))
            && classify_deferred_path(&name).is_some()
        {
            deferred_parts.insert(name, bytes);
        } else {
            unknown_parts.push((name, bytes));
        }
    }
    Ok((unknown_parts, deferred_parts))
}

/// Take back every VML part of the sheets where one may draw a header or
/// footer image instead of notes: the part that was loaded for the sheet and
/// those left in `unknown_parts`. Which of them the notes use is decided from
/// the sheet itself when they are needed, by `Workbook::note_vml_path`.
fn take_ambiguous_vml(
    sheets: &SheetParts,
    aux: &mut AuxParts,
    unknown_parts: &mut RawParts,
) -> RawParts {
    let mut parts = RawParts::new();
    for (index, vml) in aux.vml.iter_mut().enumerate() {
        let (Some(rels), Some(sheet_path)) = (sheets.rels.get(&index), sheets.paths.get(index))
        else {
            continue;
        };
        let relationships = &rels.relationships;
        let paths: Vec<String> = relationships
            .iter()
            .filter(|relationship| relationship.rel_type == rel_types::VML_DRAWING)
            .map(|relationship| resolve_relationship_target(sheet_path, &relationship.target))
            .collect();
        let [loaded, others @ ..] = paths.as_slice() else {
            continue;
        };
        if others.is_empty() && crate::workbook::has_note_relationship(relationships) {
            continue;
        }
        parts.extend(vml.take().map(|bytes| (loaded.clone(), bytes)));
        parts.extend(unknown_parts.extract_if(.., |(path, _)| others.contains(path)));
    }
    parts
}
