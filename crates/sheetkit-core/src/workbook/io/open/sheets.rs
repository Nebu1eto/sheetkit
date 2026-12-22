//! Sheet parts: relationship resolution, per-sheet relationships and the
//! worksheets that are parsed while the package opens.

use super::package::{relationship_target_is_internal, PackageParts};
use super::table_checks::{
    table_relationship_ids, validate_sheet_aux_part_ownership,
    validate_table_relationship_ownership, validate_worksheet_table_part_stream,
    validate_worksheet_table_parts,
};
use super::*;

/// Content types of the sheets that are not worksheets.
const OPAQUE_SHEET_TYPES: [&str; 4] = [
    mime_types::CHARTSHEET,
    "application/vnd.openxmlformats-officedocument.spreadsheetml.dialogsheet+xml",
    "application/vnd.ms-excel.macrosheet+xml",
    "application/vnd.ms-excel.intlmacrosheet+xml",
];

/// Per-sheet state, every vector in workbook order.
pub(super) struct SheetParts {
    /// Part path of each sheet.
    pub(super) paths: Vec<String>,
    pub(super) kinds: Vec<SheetKind>,
    /// Relationships by sheet index; sheets without a relationship part have
    /// no entry.
    pub(super) rels: HashMap<usize, Relationships>,
    /// Sheet names with the typed worksheet, empty while it is deferred.
    pub(super) worksheets: Vec<(String, OnceLock<WorksheetXml>)>,
    /// Whether the sheet is a worksheet selected by `OpenOptions::sheets`.
    pub(super) included: Vec<bool>,
    /// Whether the typed worksheet holds the real content.
    pub(super) materialized: Vec<bool>,
    /// Sparklines of the worksheets parsed during the open.
    pub(super) sparklines: Vec<Vec<crate::sparkline::SparklineConfig>>,
}

/// Resolve every sheet part, read the per-sheet relationships, and parse the
/// selected worksheets in Eager mode.
pub(super) fn read_sheets<A: ArchiveAccess>(
    archive: &mut A,
    context: &mut OpenContext<'_>,
    package: &PackageParts,
) -> Result<SheetParts> {
    // Every sheet must own a distinct internal package part in every read
    // mode, so lazy saves cannot alias or escape the package.
    let sheet_entries = &package.workbook_xml.sheets.sheets;
    let sheet_count = sheet_entries.len();
    let (paths, kinds) = resolve_sheet_parts(package)?;

    // Always loaded: needed for hyperlinks, on-demand comment loading, etc.
    let mut rels: HashMap<usize, Relationships> = HashMap::with_capacity(sheet_count);
    for (i, sheet_path) in paths.iter().enumerate() {
        let rels_path = relationship_part_path(sheet_path);
        if let Some(sheet_rels) = read_optional_xml_part::<Relationships, _>(archive, &rels_path)? {
            rels.insert(i, sheet_rels);
            context.known_paths.insert(rels_path);
        }
    }
    validate_table_relationship_ownership(
        &paths,
        &rels,
        &package.content_types,
        &package.package_paths,
    )?;
    validate_sheet_aux_part_ownership(&paths, &rels)?;

    let mut sheets = SheetParts {
        rels,
        worksheets: Vec::with_capacity(sheet_count),
        included: Vec::with_capacity(sheet_count),
        materialized: Vec::with_capacity(sheet_count),
        sparklines: vec![vec![]; sheet_count],
        paths,
        kinds,
    };
    let defer_sheets = !context.options.is_eager();
    for (sheet_idx, sheet_entry) in sheet_entries.iter().enumerate() {
        let included = sheets.kinds[sheet_idx] == SheetKind::Worksheet
            && context.options.should_parse_sheet(&sheet_entry.name);
        let parse_now = included && !defer_sheets;
        let worksheet = if parse_now {
            initialized_lock(sheets.parse_worksheet(archive, context, sheet_idx)?)
        } else if included {
            // Lazy/Stream mode + selected: keep the sheet package-backed
            // until first access.
            OnceLock::new()
        } else {
            // Opaque or filtered out (any mode): do not decompress or retain
            // the part. Keep an empty typed placeholder for queries; a clean
            // save raw-copies the original compressed entry.
            initialized_lock(WorksheetXml::default())
        };
        sheets
            .worksheets
            .push((sheet_entry.name.clone(), worksheet));
        sheets.included.push(included);
        sheets.materialized.push(parse_now);
        context.known_paths.insert(sheets.paths[sheet_idx].clone());
    }

    // Deferred sheets are validated directly from the archive; eagerly
    // parsed sheets were validated from their capture spool above.
    let archive_table_checks: Vec<bool> = sheets
        .included
        .iter()
        .map(|included| *included && defer_sheets)
        .collect();
    validate_worksheet_table_parts(archive, &sheets.paths, &sheets.rels, &archive_table_checks)?;
    Ok(sheets)
}

impl SheetParts {
    /// Parse the worksheet at `sheet_idx` and check its tables. Records its
    /// sparklines when auxiliary parts are loaded.
    ///
    /// A clean save copies the pinned package source, so no second
    /// sheet-sized raw allocation is retained. Table and sparkline checks
    /// reuse a spool captured by the same decompression.
    fn parse_worksheet<A: ArchiveAccess>(
        &mut self,
        archive: &mut A,
        context: &OpenContext<'_>,
        sheet_idx: usize,
    ) -> Result<WorksheetXml> {
        let sheet_path = &self.paths[sheet_idx];
        let skip_aux = context.options.skip_aux_parts();
        let table_ids = table_relationship_ids(self.rels.get(&sheet_idx));
        let (mut worksheet, spool) = read_eager_worksheet(
            archive,
            sheet_path,
            context.options.sheet_rows,
            !skip_aux || !table_ids.is_empty(),
            context.profile,
        )?;
        // Keep only the first N rows.
        if let Some(max_rows) = context.options.sheet_rows {
            worksheet.sheet_data.rows.truncate(max_rows as usize);
        }
        if let Some(mut spool) = spool {
            if !table_ids.is_empty() {
                validate_worksheet_table_part_stream(
                    std::io::BufReader::with_capacity(LARGE_BUF_CAPACITY, &mut spool),
                    &table_ids,
                    sheet_path,
                )?;
            }
            if !skip_aux {
                use std::io::Seek as _;
                spool.seek(std::io::SeekFrom::Start(0))?;
                let fragment = crate::workbook::source::extract_worksheet_extension_fragment(
                    std::io::BufReader::new(spool),
                )?;
                if let Some(fragment) = fragment {
                    self.sparklines[sheet_idx] =
                        parse_sparklines_from_xml(&String::from_utf8_lossy(&fragment));
                }
            }
        }
        Ok(worksheet)
    }
}

/// Decompress and parse one eagerly opened worksheet exactly once. When
/// `capture` is set, the decompressed bytes are also spooled to disk for
/// table and extension checks that must not decompress the entry again.
fn read_eager_worksheet<A: ArchiveAccess>(
    archive: &mut A,
    path: &str,
    row_limit: Option<u32>,
    capture: bool,
    profile: &crate::trust::LimitProfile,
) -> Result<(WorksheetXml, Option<std::fs::File>)> {
    let spool = if capture {
        Some(tempfile::tempfile()?)
    } else {
        None
    };
    let (parsed, source) = {
        let entry = archive.entry(path, true)?;
        let mut source = PartReader::new(entry, spool);
        let parsed = {
            let mut reader = std::io::BufReader::with_capacity(LARGE_BUF_CAPACITY, &mut source);
            let parsed = deserialize_worksheet_xml_with_row_limit(
                &mut reader,
                row_limit,
                &profile.open,
                profile.event_buffer,
            );
            if parsed.is_ok() {
                let _ = std::io::copy(&mut reader, &mut std::io::sink());
            }
            parsed
        };
        (parsed, (source.read_error, source.copy_error, source.copy))
    };
    let (read_error, copy_error, copy) = source;
    if let Some(error) = archive.pending_error() {
        return Err(error);
    }
    if let Some(message) = read_error {
        return Err(Error::Zip(message));
    }
    if let Some(error) = copy_error {
        return Err(Error::Io(error));
    }
    let worksheet = parsed?;
    let spool = match copy {
        Some(writer) => {
            use std::io::Seek as _;
            let mut file = writer
                .into_inner()
                .map_err(|error| Error::Io(error.into_error()))?;
            file.seek(std::io::SeekFrom::Start(0))?;
            Some(file)
        }
        None => None,
    };
    Ok((worksheet, spool))
}

/// Resolve the part and kind of each sheet and require a distinct, internal,
/// present part of a matching content type for every sheet.
fn resolve_sheet_parts(package: &PackageParts) -> Result<(Vec<String>, Vec<SheetKind>)> {
    const RESERVED_PARTS: [&str; 6] = [
        "[content_types].xml",
        "xl/workbook.xml",
        "xl/styles.xml",
        "xl/sharedstrings.xml",
        "xl/theme/theme1.xml",
        "xl/vbaproject.bin",
    ];
    let sheet_entries = &package.workbook_xml.sheets.sheets;
    let resolved = sheet_relationships(&package.workbook_xml, &package.workbook_rels);
    let has_opaque_sheet = resolved
        .iter()
        .flatten()
        .any(|(_, kind)| *kind != SheetKind::Worksheet);
    let not_worksheets = parts_not_typed_as(&package.content_types, &[mime_types::WORKSHEET]);
    let not_opaque_sheets = if has_opaque_sheet {
        parts_not_typed_as(&package.content_types, &OPAQUE_SHEET_TYPES)
    } else {
        HashSet::new()
    };

    let mut seen = HashSet::with_capacity(sheet_entries.len());
    let mut paths = Vec::with_capacity(sheet_entries.len());
    let mut kinds = Vec::with_capacity(sheet_entries.len());
    for (sheet, resolved) in sheet_entries.iter().zip(resolved) {
        let (relationship, kind) = resolved.ok_or_else(|| {
            Error::Internal(format!(
                "missing worksheet relationship for sheet '{}'",
                sheet.name
            ))
        })?;
        if !relationship_target_is_internal(relationship) {
            return Err(Error::InvalidArgument(format!(
                "external worksheet relationship is not allowed: {}",
                relationship.id
            )));
        }
        if relationship_target_escapes("xl/workbook.xml", &relationship.target) {
            return Err(Error::InvalidArgument(format!(
                "worksheet relationship target escapes package root: {}",
                relationship.id
            )));
        }
        let path = resolve_relationship_target("xl/workbook.xml", &relationship.target);
        let folded = path.to_ascii_lowercase();
        if !package.package_paths.contains(&path) {
            return Err(Error::InvalidArgument(format!(
                "worksheet relationship target is missing from package: {path}"
            )));
        }
        let mistyped = match kind {
            SheetKind::Worksheet => &not_worksheets,
            _ => &not_opaque_sheets,
        };
        if RESERVED_PARTS.contains(&folded.as_str())
            || folded.ends_with(".rels")
            || mistyped.contains(&folded)
        {
            return Err(Error::InvalidArgument(format!(
                "worksheet relationship target is not a {} part: {path}",
                kind.label()
            )));
        }
        if !seen.insert(folded) {
            return Err(Error::InvalidArgument(format!(
                "worksheet part is shared by multiple sheets: {path}"
            )));
        }
        paths.push(path);
        kinds.push(kind);
    }
    Ok((paths, kinds))
}

/// ASCII-lowercased paths of the parts with an override to a content type
/// other than `allowed`.
fn parts_not_typed_as(content_types: &ContentTypes, allowed: &[&str]) -> HashSet<String> {
    content_types
        .overrides
        .iter()
        .filter(|entry| !allowed.contains(&entry.content_type.as_str()))
        .map(|entry| entry.part_name.trim_start_matches('/').to_ascii_lowercase())
        .collect()
}

/// Whether a relative or absolute target leaves the package root or uses a
/// URI scheme instead of a package part name.
fn relationship_target_escapes(source_part: &str, target: &str) -> bool {
    if target.is_empty() || target.contains('\\') || target.contains(':') {
        return true;
    }
    let mut depth = if target.starts_with('/') {
        0usize
    } else {
        source_part.matches('/').count()
    };
    for segment in target.trim_start_matches('/').split('/') {
        match segment {
            "" | "." => {}
            ".." => match depth.checked_sub(1) {
                Some(next) => depth = next,
                None => return true,
            },
            _ => depth += 1,
        }
    }
    false
}
