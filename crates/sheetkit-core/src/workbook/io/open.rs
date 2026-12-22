use super::worksheet_emit::parse_sparklines_from_xml;
use super::*;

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
        // Track all ZIP entry paths that are explicitly handled so that the
        // remaining entries can be preserved as unknown parts.
        let mut known_paths: HashSet<String> = HashSet::new();

        // Validate entry names before any part is read. Names that differ
        // only by case are rejected here, so each fixed part has at most one
        // entry under ASCII case folding.
        let package_paths: HashSet<String> = archive.entry_names().into_iter().collect();
        validate_package_part_names(&package_paths)?;
        let fixed_parts = FixedPartNames::new(&package_paths);

        // Parse [Content_Types].xml
        let content_types_path = fixed_parts.entry("[Content_Types].xml");
        let mut content_types: ContentTypes = read_xml_part(archive, &content_types_path)?;
        known_paths.insert(content_types_path);

        // Infer the workbook format from the content type of xl/workbook.xml.
        let format = content_types
            .overrides
            .iter()
            .find(|o| o.part_name.eq_ignore_ascii_case("/xl/workbook.xml"))
            .and_then(|o| WorkbookFormat::from_content_type(&o.content_type))
            .unwrap_or_default();

        // Parse _rels/.rels
        let package_rels_path = fixed_parts.entry("_rels/.rels");
        let mut package_rels: Relationships = read_xml_part(archive, &package_rels_path)?;
        known_paths.insert(package_rels_path);

        // Parse xl/workbook.xml while retaining exact source bytes for
        // passthrough when its typed owner remains unchanged.
        let workbook_path = fixed_parts.entry("xl/workbook.xml");
        let raw_workbook_xml = read_bytes_part(archive, &workbook_path)?;
        let workbook_xml: WorkbookXml = deserialize_xml_bytes(&raw_workbook_xml)?;
        let workbook_xml_baseline = workbook_xml.clone();
        known_paths.insert(workbook_path);

        // Parse xl/_rels/workbook.xml.rels
        let workbook_rels_path = fixed_parts.entry("xl/_rels/workbook.xml.rels");
        let mut workbook_rels: Relationships = read_xml_part(archive, &workbook_rels_path)?;
        known_paths.insert(workbook_rels_path);

        validate_fixed_part_relationships(&package_rels, &workbook_rels, &package_paths)?;
        // Saves write fixed parts under their canonical names, so references
        // that named a case variant are rewritten to match.
        fixed_parts.canonicalize_references(
            &mut content_types,
            &mut package_rels,
            &mut workbook_rels,
        );

        // Every worksheet must own a distinct internal package part in every
        // read mode, so lazy saves cannot alias or escape the package.
        let sheet_count = workbook_xml.sheets.sheets.len();
        let worksheet_paths = resolve_worksheet_paths(
            &workbook_xml,
            &workbook_rels,
            &content_types,
            &package_paths,
        )?;

        // Parse per-sheet worksheet relationship files (optional).
        // Always loaded: needed for hyperlinks, on-demand comment loading, etc.
        let mut worksheet_rels: HashMap<usize, Relationships> = HashMap::with_capacity(sheet_count);
        for (i, sheet_path) in worksheet_paths.iter().enumerate() {
            let rels_path = relationship_part_path(sheet_path);
            if let Some(rels) = read_optional_xml_part::<Relationships, _>(archive, &rels_path)? {
                worksheet_rels.insert(i, rels);
                known_paths.insert(rels_path);
            }
        }
        validate_table_relationship_ownership(
            &worksheet_paths,
            &worksheet_rels,
            &content_types,
            &package_paths,
        )?;
        validate_sheet_aux_part_ownership(&worksheet_paths, &worksheet_rels)?;

        let skip_aux = options.skip_aux_parts();
        let mut worksheets: Vec<(String, OnceLock<WorksheetXml>)> = Vec::with_capacity(sheet_count);
        let mut raw_sheet_xml: Vec<Option<Vec<u8>>> = Vec::with_capacity(sheet_count);
        let mut sheet_included: Vec<bool> = Vec::with_capacity(sheet_count);
        let mut sheet_materialized: Vec<bool> = Vec::with_capacity(sheet_count);
        let mut eager_sparklines: Vec<Vec<crate::sparkline::SparklineConfig>> =
            vec![vec![]; sheet_count];

        let defer_sheets = !options.is_eager();

        for (sheet_idx, sheet_entry) in workbook_xml.sheets.sheets.iter().enumerate() {
            let sheet_path = &worksheet_paths[sheet_idx];
            let should_parse = options.should_parse_sheet(&sheet_entry.name);
            sheet_included.push(should_parse);

            if should_parse && !defer_sheets {
                // Eager mode + selected: parse immediately. Clean save
                // passthrough uses the pinned package source, so no second
                // sheet-sized raw allocation is retained. Table and sparkline
                // checks reuse a spool captured by the same decompression.
                let table_ids = table_relationship_ids(worksheet_rels.get(&sheet_idx));
                let capture = !skip_aux || !table_ids.is_empty();
                let (ws, spool) = read_eager_worksheet(
                    archive,
                    sheet_path,
                    options.sheet_rows,
                    capture,
                    profile,
                )?;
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
                        if let Some(fragment) =
                            crate::workbook::source::extract_worksheet_extension_fragment(
                                std::io::BufReader::new(spool),
                            )?
                        {
                            eager_sparklines[sheet_idx] =
                                parse_sparklines_from_xml(&String::from_utf8_lossy(&fragment));
                        }
                    }
                }
                worksheets.push((sheet_entry.name.clone(), initialized_lock(ws)));
                sheet_materialized.push(true);
                raw_sheet_xml.push(None);
            } else if !should_parse {
                // Filtered out (any mode): do not decompress or retain the
                // worksheet. Keep an empty typed placeholder for queries; a
                // clean save raw-copies the original compressed entry.
                worksheets.push((
                    sheet_entry.name.clone(),
                    initialized_lock(WorksheetXml::default()),
                ));
                sheet_materialized.push(false);
                raw_sheet_xml.push(None);
            } else {
                // Lazy/Stream mode + selected: keep the sheet package-backed
                // until first access. OnceLock is left empty.
                worksheets.push((sheet_entry.name.clone(), OnceLock::new()));
                sheet_materialized.push(false);
                raw_sheet_xml.push(None);
            }
            known_paths.insert(sheet_path.clone());
        }

        // Deferred sheets are validated directly from the archive; eagerly
        // parsed sheets were validated from their capture spool above.
        let archive_table_checks: Vec<bool> = sheet_included
            .iter()
            .map(|included| *included && defer_sheets)
            .collect();
        validate_worksheet_table_parts(
            archive,
            &worksheet_paths,
            &worksheet_rels,
            &archive_table_checks,
        )?;

        // Parse xl/styles.xml
        let styles_path = fixed_parts.entry("xl/styles.xml");
        let stylesheet: StyleSheet = read_xml_part(archive, &styles_path)?;
        known_paths.insert(styles_path);

        // Parse xl/sharedStrings.xml (optional -- may not exist for workbooks with no strings).
        let shared_strings_path = fixed_parts.entry("xl/sharedStrings.xml");
        let shared_strings = match read_shared_strings_part(archive, &shared_strings_path)? {
            Some(sst) => {
                known_paths.insert(shared_strings_path);
                sst
            }
            None => Sst::default(),
        };

        let sst_runtime = SharedStringTable::from_sst(shared_strings);

        // Parse xl/theme/theme1.xml (optional -- preserved as raw bytes for round-trip).
        let theme_path = fixed_parts.entry("xl/theme/theme1.xml");
        let (theme_xml, theme_colors) = match read_optional_bytes_part(archive, &theme_path)? {
            Some(bytes) => {
                let colors = sheetkit_xml::theme::parse_theme_colors(&bytes);
                (Some(bytes), colors)
            }
            None => (None, crate::theme::default_theme_colors()),
        };
        known_paths.insert(theme_path);

        // Auxiliary part parsing: skipped in Lazy/Stream mode.
        let mut sheet_comments: Vec<Option<Comments>> = vec![None; worksheets.len()];
        let mut sheet_vml: Vec<Option<Vec<u8>>> = vec![None; worksheets.len()];
        let mut drawings: Vec<(String, WsDr)> = Vec::new();
        let mut worksheet_drawings: HashMap<usize, usize> = HashMap::new();
        let mut drawing_rels: HashMap<usize, Relationships> = HashMap::new();
        let mut charts: Vec<(String, ChartSpace)> = Vec::new();
        let mut raw_charts: Vec<(String, Vec<u8>)> = Vec::new();
        let mut raw_graph_parts: HashMap<String, Vec<u8>> = HashMap::new();
        let mut images: Vec<(String, Vec<u8>)> = Vec::new();
        let mut core_properties: Option<sheetkit_xml::doc_props::CoreProperties> = None;
        let mut app_properties: Option<sheetkit_xml::doc_props::ExtendedProperties> = None;
        let mut custom_properties: Option<sheetkit_xml::doc_props::CustomProperties> = None;
        let mut raw_doc_props: HashMap<String, Vec<u8>> = HashMap::new();
        let mut pivot_cache_defs = Vec::new();
        let mut pivot_tables = Vec::new();
        let mut pivot_cache_records = Vec::new();
        let mut slicer_defs = Vec::new();
        let mut slicer_caches = Vec::new();
        let mut sheet_threaded_comments: Vec<
            Option<sheetkit_xml::threaded_comment::ThreadedComments>,
        > = vec![None; worksheets.len()];
        let mut person_list = sheetkit_xml::threaded_comment::PersonList::default();
        let sheet_sparklines = eager_sparklines;
        let sheet_sparklines_hydrated = vec![!skip_aux; worksheets.len()];
        let mut vba_blob: Option<Vec<u8>> = None;
        let mut tables: Vec<(String, sheetkit_xml::table::TableXml, usize)> = Vec::new();

        // Auxiliary parts that failed to decode or parse during an eager load.
        // They are kept deferred, as in Lazy mode, so the feature getter
        // reports the error and save writes the original bytes back.
        let mut unparsed_aux_parts: HashSet<String> = HashSet::new();
        if !skip_aux {
            let mut drawing_path_to_idx: HashMap<String, usize> = HashMap::new();
            let mut drawing_paths: HashSet<String> = HashSet::new();

            for (sheet_idx, sheet_path) in worksheet_paths.iter().enumerate() {
                let Some(rels) = worksheet_rels.get(&sheet_idx) else {
                    continue;
                };

                if let Some(comment_rel) = rels
                    .relationships
                    .iter()
                    .find(|r| r.rel_type == rel_types::COMMENTS)
                {
                    let comment_path = resolve_relationship_target(sheet_path, &comment_rel.target);
                    match read_xml_entry::<Comments, _>(
                        archive,
                        &comment_path,
                        PartPresence::Optional,
                    )? {
                        Some(Ok(comments)) => {
                            sheet_comments[sheet_idx] = Some(comments);
                            known_paths.insert(comment_path);
                        }
                        Some(Err(_)) => {
                            unparsed_aux_parts.insert(comment_path);
                        }
                        None => {}
                    }
                }

                if let Some(vml_rel) = rels
                    .relationships
                    .iter()
                    .find(|r| r.rel_type == rel_types::VML_DRAWING)
                {
                    let vml_path = resolve_relationship_target(sheet_path, &vml_rel.target);
                    if let Some(bytes) = read_optional_bytes_part(archive, &vml_path)? {
                        sheet_vml[sheet_idx] = Some(bytes);
                        known_paths.insert(vml_path);
                    }
                }

                if let Some(drawing_rel) = rels
                    .relationships
                    .iter()
                    .find(|r| r.rel_type == rel_types::DRAWING)
                {
                    let drawing_path = resolve_relationship_target(sheet_path, &drawing_rel.target);
                    drawing_paths.insert(drawing_path.clone());
                    let drawing_idx = if let Some(idx) = drawing_path_to_idx.get(&drawing_path) {
                        *idx
                    } else {
                        let Some(bytes) = read_optional_bytes_part(archive, &drawing_path)? else {
                            continue;
                        };
                        known_paths.insert(drawing_path.clone());
                        raw_graph_parts.insert(drawing_path.clone(), bytes.clone());
                        let Ok(drawing) = deserialize_xml_bytes::<WsDr>(&bytes) else {
                            continue;
                        };
                        let idx = drawings.len();
                        drawings.push((drawing_path.clone(), drawing));
                        drawing_path_to_idx.insert(drawing_path, idx);
                        idx
                    };
                    worksheet_drawings.insert(sheet_idx, drawing_idx);
                }
            }

            // Fallback: load drawing parts listed in content types even when they
            // are not discoverable via worksheet rel parsing.
            for ovr in &content_types.overrides {
                if ovr.content_type != mime_types::DRAWING {
                    continue;
                }
                let drawing_path = ovr.part_name.trim_start_matches('/').to_string();
                if !drawing_paths.insert(drawing_path.clone()) {
                    continue;
                }
                if let Some(bytes) = read_optional_bytes_part(archive, &drawing_path)? {
                    known_paths.insert(drawing_path.clone());
                    raw_graph_parts.insert(drawing_path.clone(), bytes.clone());
                    let Ok(drawing) = deserialize_xml_bytes::<WsDr>(&bytes) else {
                        continue;
                    };
                    let idx = drawings.len();
                    drawings.push((drawing_path.clone(), drawing));
                    drawing_path_to_idx.insert(drawing_path, idx);
                }
            }

            let mut seen_chart_paths: HashSet<String> = HashSet::new();
            let mut seen_image_paths: HashSet<String> = HashSet::new();

            for drawing_path in drawing_paths {
                let drawing_rels_path = relationship_part_path(&drawing_path);
                let Some(rels_bytes) = read_optional_bytes_part(archive, &drawing_rels_path)?
                else {
                    continue;
                };
                known_paths.insert(drawing_rels_path.clone());
                raw_graph_parts.insert(drawing_rels_path, rels_bytes.clone());
                let Ok(rels) = deserialize_xml_bytes::<Relationships>(&rels_bytes) else {
                    continue;
                };
                let Some(&drawing_idx) = drawing_path_to_idx.get(&drawing_path) else {
                    continue;
                };

                for rel in &rels.relationships {
                    if rel.rel_type == rel_types::CHART {
                        let chart_path = resolve_relationship_target(&drawing_path, &rel.target);
                        if seen_chart_paths.insert(chart_path.clone()) {
                            let Some(bytes) = read_optional_bytes_part(archive, &chart_path)?
                            else {
                                continue;
                            };
                            known_paths.insert(chart_path.clone());
                            match deserialize_xml_bytes::<ChartSpace>(&bytes) {
                                Ok(chart) => {
                                    raw_graph_parts.insert(chart_path.clone(), bytes);
                                    charts.push((chart_path, chart));
                                }
                                Err(_) => {
                                    raw_charts.push((chart_path, bytes));
                                }
                            }
                        }
                    } else if rel.rel_type == rel_types::IMAGE {
                        let image_path = resolve_relationship_target(&drawing_path, &rel.target);
                        if seen_image_paths.insert(image_path.clone()) {
                            if let Some(bytes) = read_optional_bytes_part(archive, &image_path)? {
                                known_paths.insert(image_path.clone());
                                images.push((image_path, bytes));
                            }
                        }
                    }
                }

                drawing_rels.insert(drawing_idx, rels);
            }

            // Fallback: load chart parts listed in content types even when no
            // drawing relationship was read.
            for ovr in &content_types.overrides {
                if ovr.content_type != mime_types::CHART {
                    continue;
                }
                let chart_path = ovr.part_name.trim_start_matches('/').to_string();
                if seen_chart_paths.insert(chart_path.clone()) {
                    let Some(bytes) = read_optional_bytes_part(archive, &chart_path)? else {
                        continue;
                    };
                    known_paths.insert(chart_path.clone());
                    match deserialize_xml_bytes::<ChartSpace>(&bytes) {
                        Ok(chart) => {
                            raw_graph_parts.insert(chart_path.clone(), bytes);
                            charts.push((chart_path, chart));
                        }
                        Err(_) => {
                            raw_charts.push((chart_path, bytes));
                        }
                    }
                }
            }

            // Parse each document-property part independently while retaining
            // its original bytes, including malformed or unsupported content.
            let core_path = fixed_parts.entry("docProps/core.xml");
            if let Some(bytes) = read_optional_bytes_part(archive, &core_path)? {
                core_properties = std::str::from_utf8(&bytes)
                    .ok()
                    .and_then(|xml| sheetkit_xml::doc_props::deserialize_core_properties(xml).ok());
                raw_doc_props.insert("docProps/core.xml".to_string(), bytes);
                known_paths.insert(core_path);
            }
            let app_path = fixed_parts.entry("docProps/app.xml");
            if let Some(bytes) = read_optional_bytes_part(archive, &app_path)? {
                app_properties = deserialize_xml_bytes(&bytes).ok();
                raw_doc_props.insert("docProps/app.xml".to_string(), bytes);
                known_paths.insert(app_path);
            }
            let custom_path = fixed_parts.entry("docProps/custom.xml");
            if let Some(bytes) = read_optional_bytes_part(archive, &custom_path)? {
                custom_properties = std::str::from_utf8(&bytes).ok().and_then(|xml| {
                    sheetkit_xml::doc_props::deserialize_custom_properties(xml).ok()
                });
                raw_doc_props.insert("docProps/custom.xml".to_string(), bytes);
                known_paths.insert(custom_path);
            }

            // Parse pivot cache definitions, pivot tables, and pivot cache records.
            for ovr in &content_types.overrides {
                let path = ovr.part_name.trim_start_matches('/');
                if ovr.content_type == mime_types::PIVOT_CACHE_DEFINITION {
                    if let Some(pcd) = read_optional_xml_part::<
                        sheetkit_xml::pivot_cache::PivotCacheDefinition,
                        _,
                    >(archive, path)?
                    {
                        known_paths.insert(path.to_string());
                        pivot_cache_defs.push((path.to_string(), pcd));
                    }
                } else if ovr.content_type == mime_types::PIVOT_TABLE {
                    if let Some(pt) = read_optional_xml_part::<
                        sheetkit_xml::pivot_table::PivotTableDefinition,
                        _,
                    >(archive, path)?
                    {
                        known_paths.insert(path.to_string());
                        pivot_tables.push((path.to_string(), pt));
                    }
                } else if ovr.content_type == mime_types::PIVOT_CACHE_RECORDS {
                    if let Some(pcr) = read_optional_xml_part::<
                        sheetkit_xml::pivot_cache::PivotCacheRecords,
                        _,
                    >(archive, path)?
                    {
                        known_paths.insert(path.to_string());
                        pivot_cache_records.push((path.to_string(), pcr));
                    }
                }
            }

            // Parse slicer definitions and slicer cache definitions.
            for ovr in &content_types.overrides {
                let path = ovr.part_name.trim_start_matches('/');
                if ovr.content_type == mime_types::SLICER {
                    if let Some(sd) = read_optional_xml_part::<
                        sheetkit_xml::slicer::SlicerDefinitions,
                        _,
                    >(archive, path)?
                    {
                        known_paths.insert(path.to_string());
                        slicer_defs.push((path.to_string(), sd));
                    }
                } else if ovr.content_type == mime_types::SLICER_CACHE {
                    if let Some(raw) = read_optional_part(archive, path, true, false)? {
                        if let Some(scd) = std::str::from_utf8(&raw)
                            .ok()
                            .and_then(sheetkit_xml::slicer::parse_slicer_cache)
                        {
                            known_paths.insert(path.to_string());
                            slicer_caches.push((path.to_string(), scd));
                        }
                    }
                }
            }

            // Parse threaded comments per-sheet and the workbook-level person list.
            // Lazy hydration is all-or-nothing for these parts, so one failure
            // keeps all of them deferred.
            let mut threaded_paths: Vec<String> = Vec::new();
            let mut threaded_parse_failed = false;
            for (sheet_idx, sheet_path) in worksheet_paths.iter().enumerate() {
                let Some(rels) = worksheet_rels.get(&sheet_idx) else {
                    continue;
                };
                if let Some(tc_rel) = rels.relationships.iter().find(|r| {
                    r.rel_type == sheetkit_xml::threaded_comment::REL_TYPE_THREADED_COMMENT
                }) {
                    let tc_path = resolve_relationship_target(sheet_path, &tc_rel.target);
                    match read_xml_entry::<sheetkit_xml::threaded_comment::ThreadedComments, _>(
                        archive,
                        &tc_path,
                        PartPresence::Optional,
                    )? {
                        Some(Ok(tc)) => {
                            sheet_threaded_comments[sheet_idx] = Some(tc);
                            known_paths.insert(tc_path.clone());
                        }
                        Some(Err(_)) => {
                            threaded_parse_failed = true;
                        }
                        None => {}
                    }
                    threaded_paths.push(tc_path);
                }
            }

            // Parse person list (workbook-level).
            person_list = {
                let mut found = None;
                if let Some(person_rel) = workbook_rels
                    .relationships
                    .iter()
                    .find(|r| r.rel_type == sheetkit_xml::threaded_comment::REL_TYPE_PERSON)
                {
                    let person_path =
                        resolve_relationship_target("xl/workbook.xml", &person_rel.target);
                    match read_xml_entry::<sheetkit_xml::threaded_comment::PersonList, _>(
                        archive,
                        &person_path,
                        PartPresence::Optional,
                    )? {
                        Some(Ok(pl)) => {
                            known_paths.insert(person_path);
                            found = Some(pl);
                        }
                        Some(Err(_)) => {
                            threaded_parse_failed = true;
                            threaded_paths.push(person_path);
                        }
                        None => {}
                    }
                }
                if found.is_none() && !threaded_parse_failed {
                    match read_xml_entry::<sheetkit_xml::threaded_comment::PersonList, _>(
                        archive,
                        "xl/persons/person.xml",
                        PartPresence::Optional,
                    )? {
                        Some(Ok(pl)) => {
                            known_paths.insert("xl/persons/person.xml".to_string());
                            found = Some(pl);
                        }
                        Some(Err(_)) => {
                            threaded_parse_failed = true;
                            threaded_paths.push("xl/persons/person.xml".to_string());
                        }
                        None => {}
                    }
                }
                found.unwrap_or_default()
            };
            if threaded_parse_failed {
                for path in threaded_paths {
                    known_paths.remove(&path);
                    unparsed_aux_parts.insert(path);
                }
                sheet_threaded_comments.fill(None);
                person_list = sheetkit_xml::threaded_comment::PersonList::default();
            }

            // Parse table parts referenced from worksheet relationships.
            for (sheet_idx, sheet_path) in worksheet_paths.iter().enumerate() {
                let Some(rels) = worksheet_rels.get(&sheet_idx) else {
                    continue;
                };
                for rel in &rels.relationships {
                    if rel.rel_type != rel_types::TABLE {
                        continue;
                    }
                    let table_path = resolve_relationship_target(sheet_path, &rel.target);
                    // parse_table_xml keeps extLst/sortState and the source
                    // snapshot used for byte-identical passthrough.
                    let Some(bytes) = read_optional_part(archive, &table_path, true, false)? else {
                        continue;
                    };
                    let parsed = std::str::from_utf8(&bytes)
                        .ok()
                        .and_then(|xml| sheetkit_xml::table::parse_table_xml(xml).ok());
                    if let Some(table_xml) = parsed {
                        known_paths.insert(table_path.clone());
                        tables.push((table_path, table_xml, sheet_idx));
                    } else {
                        unparsed_aux_parts.insert(table_path);
                    }
                }
            }
        }

        // VBA access and preservation must not depend on eager/lazy auxiliary
        // parsing. Apply the independent VBA input limit before retaining it.
        let mut vba_candidates: Vec<String> = workbook_rels
            .relationships
            .iter()
            .filter(|relationship| relationship.rel_type == VBA_PROJECT_REL_TYPE)
            .map(|relationship| {
                resolve_relationship_target("xl/workbook.xml", &relationship.target)
            })
            .collect();
        if !vba_candidates
            .iter()
            .any(|path| is_canonical_vba_package_path(path))
        {
            vba_candidates.push("xl/vbaProject.bin".to_string());
        }
        for path in vba_candidates {
            if let Some(bytes) = read_optional_part(archive, &path, false, true)? {
                crate::vba::validate_vba_input_for(&bytes, profile.vba, profile.trust)?;
                known_paths.insert(path);
                vba_blob = Some(bytes);
                break;
            }
        }

        let sheet_form_controls: Vec<Vec<crate::control::FormControlConfig>> =
            vec![vec![]; worksheets.len()];
        let sheet_controls_dirty = vec![false; worksheets.len()];

        // Build sheet name -> index lookup.
        let mut sheet_name_index = HashMap::with_capacity(worksheets.len());
        for (i, (name, _)) in worksheets.iter().enumerate() {
            sheet_name_index.insert(name.clone(), i);
        }

        // Collect remaining ZIP entries. In Lazy/Stream mode, unhandled entries
        // go into deferred_parts (typed index); in Eager mode, they go into
        // unknown_parts for round-trip preservation.
        let mut unknown_parts: Vec<(String, Vec<u8>)> = Vec::new();
        let mut deferred_parts = crate::workbook::aux::DeferredAuxParts::new();
        for name in archive.entry_names() {
            if !known_paths.contains(&name) {
                // Every remaining entry is preserved, so a corrupt one must
                // fail the open instead of disappearing on the next save.
                let bytes = read_bytes_part(archive, &name)?;
                // A fixed part left unread here (document properties in Lazy
                // mode) is kept under its canonical name, the name that
                // hydration looks up and that saves write.
                let name = fixed_parts.canonical(&name).map_or(name, str::to_string);
                if (skip_aux || unparsed_aux_parts.contains(&name))
                    && crate::workbook::aux::classify_deferred_path(&name).is_some()
                {
                    deferred_parts.insert(name, bytes);
                } else {
                    unknown_parts.push((name, bytes));
                }
            }
        }

        // Eagerly parsed sheets were validated and indexed by
        // `deserialize_worksheet_xml_with_row_limit`; filtered sheets hold
        // empty placeholders. Deferred sheets (empty OnceLock) are skipped
        // here; they are post-processed on demand when hydrated.
        for (_name, ws_lock) in &mut worksheets {
            let Some(ws) = ws_lock.get_mut() else {
                continue;
            };

            // Apply sheet_rows limit: keep only the first N rows.
            if let Some(max_rows) = options.sheet_rows {
                ws.sheet_data.rows.truncate(max_rows as usize);
            }
        }

        if let Some(error) = archive.pending_error() {
            return Err(error);
        }
        // Parts whose decode failures are tolerated still charged the budget.
        check_element_budget()?;

        Ok(Self {
            format,
            content_types,
            package_rels,
            workbook_xml,
            raw_workbook_xml: Some(raw_workbook_xml),
            workbook_xml_baseline: Some(workbook_xml_baseline),
            workbook_rels,
            worksheets,
            stylesheet,
            sst_runtime,
            sheet_comments,
            charts,
            raw_charts,
            drawings,
            raw_graph_parts,
            dirty_graph_parts: HashSet::new(),
            images,
            worksheet_drawings,
            worksheet_rels,
            drawing_rels,
            core_properties,
            app_properties,
            custom_properties,
            raw_doc_props,
            dirty_doc_props: HashSet::new(),
            pivot_tables,
            pivot_cache_defs,
            pivot_cache_records,
            theme_xml,
            theme_colors,
            sheet_name_index,
            sheet_sparklines,
            sheet_sparklines_hydrated,
            sheet_vml,
            unknown_parts,
            deferred_parts,
            vba_blob,
            tables,
            // Every opened sheet retains raw bytes and starts clean. A later
            // owner mutation marks only its sheet dirty.
            sheet_dirty: vec![false; raw_sheet_xml.len()],
            sheet_included,
            sheet_materialized,
            sheet_package_backed: vec![true; sheet_count],
            raw_sheet_xml,
            raw_sheet_extensions: vec![None; sheet_count],
            slicer_defs,
            slicer_caches,
            sheet_threaded_comments,
            person_list,
            sheet_form_controls,
            sheet_controls_dirty,
            streamed_sheets: HashMap::new(),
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
}

fn resolve_checked_table_target(source_part: &str, target: &str) -> Result<String> {
    if target.is_empty()
        || target.contains('\\')
        || target
            .chars()
            .any(|character| matches!(character, '?' | '#' | '\0'))
        || target.split('/').any(|segment| segment == ".")
    {
        return Err(Error::InvalidArgument(
            "invalid table relationship target".to_string(),
        ));
    }

    let mut segments: Vec<&str> = if target.starts_with('/') {
        Vec::new()
    } else {
        source_part
            .rsplit_once('/')
            .map(|(directory, _)| directory.split('/').collect())
            .unwrap_or_default()
    };

    for segment in target.trim_start_matches('/').split('/') {
        match segment {
            "" => {
                return Err(Error::InvalidArgument(
                    "invalid table relationship target".to_string(),
                ));
            }
            ".." => {
                if segments.pop().is_none() {
                    return Err(Error::InvalidArgument(
                        "table relationship target escapes package root".to_string(),
                    ));
                }
            }
            value if value.contains(':') => {
                return Err(Error::InvalidArgument(
                    "external table relationship target is not allowed".to_string(),
                ));
            }
            value => segments.push(value),
        }
    }

    let resolved = segments.join("/");
    if !resolved.starts_with("xl/tables/") || !resolved.ends_with(".xml") {
        return Err(Error::InvalidArgument(format!(
            "table relationship target is outside xl/tables: {resolved}"
        )));
    }
    Ok(resolved)
}

fn validate_table_relationship_ownership(
    worksheet_paths: &[String],
    worksheet_rels: &HashMap<usize, Relationships>,
    content_types: &ContentTypes,
    package_paths: &HashSet<String>,
) -> Result<HashMap<String, usize>> {
    let mut declared_tables = HashSet::new();
    for entry in &content_types.overrides {
        if entry.content_type != mime_types::TABLE {
            continue;
        }
        if !entry.part_name.starts_with('/') {
            return Err(Error::InvalidArgument(
                "table content type path must be package-absolute".to_string(),
            ));
        }
        let path = resolve_checked_table_target("", &entry.part_name)?;
        if !declared_tables.insert(path.clone()) {
            return Err(Error::InvalidArgument(format!(
                "duplicate table content type declaration: {path}"
            )));
        }
        if !package_paths.contains(&path) {
            return Err(Error::InvalidArgument(format!(
                "table relationship target is missing from package: {path}"
            )));
        }
    }

    let mut owners = HashMap::new();
    for (sheet_index, relationships) in worksheet_rels {
        let sheet_path = worksheet_paths.get(*sheet_index).ok_or_else(|| {
            Error::InvalidArgument(format!(
                "table relationship references unknown sheet index {sheet_index}"
            ))
        })?;
        let mut id_counts: HashMap<&str, usize> = HashMap::new();
        for relationship in &relationships.relationships {
            *id_counts.entry(&relationship.id).or_default() += 1;
        }

        for relationship in &relationships.relationships {
            if relationship.rel_type != rel_types::TABLE {
                continue;
            }
            if !relationship_target_is_internal(relationship) {
                return Err(Error::InvalidArgument(format!(
                    "external table relationship is not allowed: {}",
                    relationship.id
                )));
            }
            if relationship.id.is_empty() || id_counts[relationship.id.as_str()] != 1 {
                return Err(Error::InvalidArgument(format!(
                    "duplicate or empty table relationship id: {}",
                    relationship.id
                )));
            }

            let path = resolve_checked_table_target(sheet_path, &relationship.target)?;
            if !declared_tables.contains(&path) || !package_paths.contains(&path) {
                return Err(Error::InvalidArgument(format!(
                    "table relationship target is missing or undeclared: {path}"
                )));
            }
            if let Some(previous_owner) = owners.insert(path.clone(), *sheet_index) {
                return Err(Error::InvalidArgument(format!(
                    "table part has multiple owners ({previous_owner}, {sheet_index}): {path}"
                )));
            }
        }
    }

    for path in declared_tables {
        if !owners.contains_key(&path) {
            return Err(Error::InvalidArgument(format!(
                "table part has no worksheet relationship owner: {path}"
            )));
        }
    }
    Ok(owners)
}

/// Reject comments, VML and threaded-comment parts that are the target of
/// relationships from more than one sheet, or of relationships of different
/// types. Each of these parts belongs to exactly one sheet: an aliased part
/// would be read for a single sheet in lazy mode but for every sheet in eager
/// mode, and save rewrites it from only one owner. Part names compare
/// ASCII case-insensitively, as OPC requires.
fn validate_sheet_aux_part_ownership(
    worksheet_paths: &[String],
    worksheet_rels: &HashMap<usize, Relationships>,
) -> Result<()> {
    const OWNED_REL_TYPES: [&str; 3] = [
        rel_types::COMMENTS,
        rel_types::VML_DRAWING,
        sheetkit_xml::threaded_comment::REL_TYPE_THREADED_COMMENT,
    ];
    let mut owners: HashMap<String, (usize, &str)> = HashMap::new();
    for (sheet_idx, sheet_path) in worksheet_paths.iter().enumerate() {
        let Some(relationships) = worksheet_rels.get(&sheet_idx) else {
            continue;
        };
        for relationship in &relationships.relationships {
            let Some(rel_type) = OWNED_REL_TYPES
                .into_iter()
                .find(|rel_type| *rel_type == relationship.rel_type)
            else {
                continue;
            };
            if !relationship_target_is_internal(relationship) {
                continue;
            }
            let path = resolve_relationship_target(sheet_path, &relationship.target);
            let owner = *owners
                .entry(path.to_ascii_lowercase())
                .or_insert((sheet_idx, rel_type));
            if owner != (sheet_idx, rel_type) {
                return Err(Error::InvalidArgument(format!(
                    "worksheet part is shared by multiple owners: {path}"
                )));
            }
        }
    }
    Ok(())
}

fn resolved_namespace_is(result: &quick_xml::name::ResolveResult<'_>, expected: &str) -> bool {
    matches!(
        result,
        quick_xml::name::ResolveResult::Bound(namespace)
            if namespace.as_ref() == expected
    )
}

fn table_part_relationship_id(
    namespaces: &sheetkit_xml::namespace_resolver::NamespaceResolver,
    element: &quick_xml::events::BytesStart<'_>,
    sheet_path: &str,
) -> Result<String> {
    let mut relationship_id = None;
    for attribute in element.attributes() {
        let attribute = attribute.map_err(|error| Error::XmlParse(error.to_string()))?;
        let (namespace, local_name) = namespaces.resolve_attribute(attribute.key);
        if local_name.as_ref() == "id"
            && resolved_namespace_is(&namespace, sheetkit_xml::namespaces::RELATIONSHIPS)
        {
            if relationship_id.is_some() {
                return Err(Error::InvalidArgument(format!(
                    "worksheet tablePart has duplicate r:id attributes: {sheet_path}"
                )));
            }
            relationship_id = Some(
                quick_xml::escape::unescape(&attribute.value)
                    .map_err(|error| Error::XmlParse(error.to_string()))?
                    .into_owned(),
            );
        }
    }
    relationship_id.ok_or_else(|| {
        Error::InvalidArgument(format!("worksheet tablePart is missing r:id: {sheet_path}"))
    })
}

fn validate_worksheet_table_parts<A: ArchiveAccess>(
    archive: &mut A,
    worksheet_paths: &[String],
    worksheet_rels: &HashMap<usize, Relationships>,
    sheet_checked: &[bool],
) -> Result<()> {
    for (sheet_index, relationships) in worksheet_rels {
        if !sheet_checked.get(*sheet_index).copied().unwrap_or(false) {
            continue;
        }
        let expected_ids = table_relationship_ids(Some(relationships));
        if expected_ids.is_empty() {
            continue;
        }

        let sheet_path = worksheet_paths.get(*sheet_index).ok_or_else(|| {
            Error::InvalidArgument(format!(
                "table relationship references unknown sheet index {sheet_index}"
            ))
        })?;
        let (result, read_error) = {
            let entry = archive.entry(sheet_path, true)?;
            let mut source = PartReader::new(entry, None);
            let result = validate_worksheet_table_part_stream(
                std::io::BufReader::with_capacity(LARGE_BUF_CAPACITY, &mut source),
                &expected_ids,
                sheet_path,
            );
            (result, source.read_error)
        };
        if let Some(error) = archive.pending_error() {
            return Err(error);
        }
        if let Some(message) = read_error {
            return Err(Error::Zip(message));
        }
        result?;
    }
    Ok(())
}

/// Table relationship ids declared by one worksheet relationship part.
fn table_relationship_ids(relationships: Option<&Relationships>) -> HashSet<String> {
    relationships
        .into_iter()
        .flat_map(|relationships| &relationships.relationships)
        .filter(|relationship| relationship.rel_type == rel_types::TABLE)
        .map(|relationship| relationship.id.clone())
        .collect()
}

/// Check that a worksheet's `tableParts` list matches its table relationships.
fn validate_worksheet_table_part_stream<R: std::io::BufRead>(
    source: R,
    expected_ids: &HashSet<String>,
    sheet_path: &str,
) -> Result<()> {
    let mut reader = quick_xml::Reader::from_reader(source);
    // Text is not decoded here; accept a bare `&` as quick-xml 0.36 did.
    reader.config_mut().allow_dangling_amp = true;
    let mut namespaces = sheetkit_xml::namespace_resolver::NamespaceResolver::new();
    let mut buffer = Vec::with_capacity(4096);
    let mut declared_count = None;
    let mut seen_container = false;
    let mut in_container = false;
    let mut open_table_part = false;
    let mut actual_ids = HashSet::with_capacity(expected_ids.len());

    loop {
        buffer.clear();
        let event = reader
            .read_event_into(&mut buffer)
            .map_err(|error| Error::XmlParse(error.to_string()))?;
        namespaces
            .observe(&event)
            .map_err(|error| Error::XmlParse(error.to_string()))?;
        // Resolve only candidate elements; most events never need a namespace.
        let is_spreadsheet_ml = |name: quick_xml::name::QName<'_>| {
            resolved_namespace_is(
                &namespaces.resolve_element(name).0,
                sheetkit_xml::namespaces::SPREADSHEET_ML,
            )
        };
        if open_table_part {
            match event {
                quick_xml::events::Event::End(element)
                    if element.local_name().as_ref() == "tablePart"
                        && is_spreadsheet_ml(element.name()) =>
                {
                    open_table_part = false;
                    continue;
                }
                quick_xml::events::Event::Text(text)
                    if text.as_bytes().iter().all(u8::is_ascii_whitespace) =>
                {
                    continue;
                }
                quick_xml::events::Event::Comment(_) => continue,
                _ => {
                    return Err(Error::InvalidArgument(format!(
                        "worksheet tablePart must be empty: {sheet_path}"
                    )));
                }
            }
        }
        match event {
            quick_xml::events::Event::Start(element)
                if element.local_name().as_ref() == "tableParts"
                    && is_spreadsheet_ml(element.name()) =>
            {
                if seen_container {
                    return Err(Error::InvalidArgument(format!(
                        "worksheet has duplicate tableParts containers: {sheet_path}"
                    )));
                }
                seen_container = true;
                in_container = true;
                for attribute in element.attributes() {
                    let attribute =
                        attribute.map_err(|error| Error::XmlParse(error.to_string()))?;
                    let (attribute_namespace, local_name) =
                        namespaces.resolve_attribute(attribute.key);
                    if matches!(attribute_namespace, quick_xml::name::ResolveResult::Unbound)
                        && local_name.as_ref() == "count"
                    {
                        if declared_count.is_some() {
                            return Err(Error::InvalidArgument(format!(
                                "worksheet tableParts has duplicate count attributes: {sheet_path}"
                            )));
                        }
                        declared_count = Some(
                            quick_xml::escape::unescape(&attribute.value)
                                .map_err(|error| Error::XmlParse(error.to_string()))?
                                .parse::<u32>()
                                .map_err(|error| Error::XmlParse(error.to_string()))?,
                        );
                    }
                }
            }
            quick_xml::events::Event::End(element)
                if element.local_name().as_ref() == "tableParts"
                    && is_spreadsheet_ml(element.name()) =>
            {
                in_container = false;
            }
            quick_xml::events::Event::Empty(element)
                if in_container
                    && element.local_name().as_ref() == "tablePart"
                    && is_spreadsheet_ml(element.name()) =>
            {
                let relationship_id =
                    table_part_relationship_id(&namespaces, &element, sheet_path)?;
                if !actual_ids.insert(relationship_id) || actual_ids.len() > expected_ids.len() {
                    return Err(Error::InvalidArgument(format!(
                        "worksheet tableParts do not match table relationships: {sheet_path}"
                    )));
                }
            }
            quick_xml::events::Event::Start(element)
                if in_container
                    && element.local_name().as_ref() == "tablePart"
                    && is_spreadsheet_ml(element.name()) =>
            {
                let relationship_id =
                    table_part_relationship_id(&namespaces, &element, sheet_path)?;
                if !actual_ids.insert(relationship_id) || actual_ids.len() > expected_ids.len() {
                    return Err(Error::InvalidArgument(format!(
                        "worksheet tableParts do not match table relationships: {sheet_path}"
                    )));
                }
                open_table_part = true;
            }
            quick_xml::events::Event::Eof => break,
            _ => {}
        }
    }

    if open_table_part || declared_count.is_some_and(|count| count as usize != actual_ids.len()) {
        return Err(Error::InvalidArgument(format!(
            "worksheet tableParts count does not match entries: {sheet_path}"
        )));
    }
    if actual_ids.len() != expected_ids.len()
        || !actual_ids
            .iter()
            .all(|relationship_id| expected_ids.contains(relationship_id.as_str()))
    {
        return Err(Error::InvalidArgument(format!(
            "worksheet tableParts do not match table relationships: {sheet_path}"
        )));
    }
    Ok(())
}

pub(crate) fn validate_materialized_worksheet_table_parts(
    worksheet: &WorksheetXml,
    relationships: Option<&Relationships>,
    sheet_path: &str,
) -> Result<()> {
    let expected_ids: HashSet<&str> = relationships
        .into_iter()
        .flat_map(|relationships| &relationships.relationships)
        .filter(|relationship| relationship.rel_type == rel_types::TABLE)
        .map(|relationship| relationship.id.as_str())
        .collect();
    if expected_ids.is_empty() {
        return Ok(());
    }
    let Some(table_parts) = &worksheet.table_parts else {
        return Err(Error::InvalidArgument(format!(
            "worksheet tableParts do not match table relationships: {sheet_path}"
        )));
    };
    if table_parts
        .count
        .is_some_and(|count| usize::try_from(count).ok() != Some(table_parts.table_parts.len()))
    {
        return Err(Error::InvalidArgument(format!(
            "worksheet tableParts count does not match entries: {sheet_path}"
        )));
    }
    let actual_ids: HashSet<&str> = table_parts
        .table_parts
        .iter()
        .map(|table_part| table_part.r_id.as_str())
        .collect();
    if actual_ids.len() != table_parts.table_parts.len()
        || actual_ids.len() != expected_ids.len()
        || !actual_ids.iter().all(|id| expected_ids.contains(id))
    {
        return Err(Error::InvalidArgument(format!(
            "worksheet tableParts do not match table relationships: {sheet_path}"
        )));
    }
    Ok(())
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

/// Reject ZIP entry names that are not OPC part names (traversal segments,
/// absolute or drive paths, backslashes, control characters) and part names
/// that differ only by ASCII case. OPC part names are case-insensitive, so
/// such entries alias one logical part.
fn validate_package_part_names(package_paths: &HashSet<String>) -> Result<()> {
    let mut folded = HashSet::with_capacity(package_paths.len());
    for path in package_paths {
        if !crate::workbook_paths::is_valid_package_entry_name(path) {
            return Err(Error::InvalidArgument(format!(
                "package entry name is not a valid part name: {path:?}"
            )));
        }
        if !folded.insert(path.to_ascii_lowercase()) {
            return Err(Error::InvalidArgument(format!(
                "package part names differ only by case: {path}"
            )));
        }
    }
    Ok(())
}

/// Part names that SheetKit reads at fixed locations rather than through a
/// relationship. OPC part names compare case-insensitively, so these parts
/// are found under any letter case; every other part is resolved exactly.
const FIXED_PART_NAMES: [&str; 10] = [
    "[Content_Types].xml",
    "_rels/.rels",
    "xl/workbook.xml",
    "xl/_rels/workbook.xml.rels",
    "xl/styles.xml",
    "xl/sharedStrings.xml",
    "xl/theme/theme1.xml",
    "docProps/core.xml",
    "docProps/app.xml",
    "docProps/custom.xml",
];

/// Entry names of the fixed parts that a package stores under a different
/// letter case than the canonical name. Built after
/// `validate_package_part_names` has rejected names that differ only by
/// case, so each canonical name has at most one entry.
struct FixedPartNames {
    variants: HashMap<&'static str, String>,
}

impl FixedPartNames {
    fn new(package_paths: &HashSet<String>) -> Self {
        let mut variants = HashMap::new();
        for path in package_paths {
            if let Some(canonical) = FIXED_PART_NAMES
                .iter()
                .find(|canonical| path.eq_ignore_ascii_case(canonical))
            {
                if path != canonical {
                    variants.insert(*canonical, path.clone());
                }
            }
        }
        Self { variants }
    }

    /// Entry name to read the fixed part `canonical` from. The canonical
    /// name itself when the package stores no case variant.
    fn entry(&self, canonical: &'static str) -> String {
        self.variants
            .get(canonical)
            .cloned()
            .unwrap_or_else(|| canonical.to_string())
    }

    /// Canonical name of the fixed part stored under the case variant
    /// `entry`, or `None` when `entry` is not such a variant.
    fn canonical(&self, entry: &str) -> Option<&'static str> {
        self.variants
            .iter()
            .find(|(_, variant)| variant.as_str() == entry)
            .map(|(canonical, _)| *canonical)
    }

    /// Rewrite content-type overrides and package or workbook relationship
    /// targets that name a fixed part stored under a case variant, so they
    /// match the canonical name that saves write. References to other
    /// parts, and to fixed parts stored under their canonical name, are
    /// left unchanged.
    fn canonicalize_references(
        &self,
        content_types: &mut ContentTypes,
        package_rels: &mut Relationships,
        workbook_rels: &mut Relationships,
    ) {
        if self.variants.is_empty() {
            return;
        }
        let canonical_for = |path: &str| {
            self.variants
                .keys()
                .copied()
                .find(|canonical| path.eq_ignore_ascii_case(canonical) && path != *canonical)
        };
        for entry in &mut content_types.overrides {
            if let Some(canonical) = canonical_for(entry.part_name.trim_start_matches('/')) {
                entry.part_name = format!("/{canonical}");
            }
        }
        for (source, relationships) in [("", package_rels), ("xl/workbook.xml", workbook_rels)] {
            for relationship in &mut relationships.relationships {
                if !relationship_target_is_internal(relationship) {
                    continue;
                }
                let resolved = resolve_relationship_target(source, &relationship.target);
                let Some(canonical) = canonical_for(&resolved) else {
                    continue;
                };
                let source_dir = source.rsplit_once('/').map_or("", |(dir, _)| dir);
                relationship.target = if relationship.target.starts_with('/') {
                    format!("/{canonical}")
                } else if source_dir.is_empty() {
                    canonical.to_string()
                } else if let Some(relative) = canonical
                    .strip_prefix(source_dir)
                    .and_then(|rest| rest.strip_prefix('/'))
                {
                    relative.to_string()
                } else {
                    format!("/{canonical}")
                };
            }
        }
    }
}

/// Reject a package whose relationships point the workbook, styles, shared
/// strings or theme at a different existing part than the fixed name that
/// SheetKit reads, which would make SheetKit read other content than a
/// relationship-following consumer. A target naming the fixed part under
/// another letter case names the same part. Dangling and external targets
/// name no alternative content and are left alone.
fn validate_fixed_part_relationships(
    package_rels: &Relationships,
    workbook_rels: &Relationships,
    package_paths: &HashSet<String>,
) -> Result<()> {
    let folded: HashSet<String> = package_paths
        .iter()
        .map(|path| path.to_ascii_lowercase())
        .collect();
    let checks = [
        (
            "",
            package_rels,
            rel_types::OFFICE_DOCUMENT,
            "xl/workbook.xml",
        ),
        (
            "xl/workbook.xml",
            workbook_rels,
            rel_types::STYLES,
            "xl/styles.xml",
        ),
        (
            "xl/workbook.xml",
            workbook_rels,
            rel_types::SHARED_STRINGS,
            "xl/sharedStrings.xml",
        ),
        (
            "xl/workbook.xml",
            workbook_rels,
            rel_types::THEME,
            "xl/theme/theme1.xml",
        ),
    ];
    for (source, relationships, rel_type, fixed) in checks {
        for relationship in relationships
            .relationships
            .iter()
            .filter(|relationship| relationship.rel_type == rel_type)
        {
            if !relationship_target_is_internal(relationship) {
                continue;
            }
            let target =
                resolve_relationship_target(source, &relationship.target).to_ascii_lowercase();
            if !target.eq_ignore_ascii_case(fixed) && folded.contains(&target) {
                return Err(Error::InvalidArgument(format!(
                    "relationship {} targets {target}, but this part must be {fixed}",
                    relationship.id
                )));
            }
        }
    }
    Ok(())
}

/// Resolve each sheet's worksheet part and require a distinct, internal,
/// present worksheet part for every sheet.
fn resolve_worksheet_paths(
    workbook_xml: &WorkbookXml,
    workbook_rels: &Relationships,
    content_types: &ContentTypes,
    package_paths: &HashSet<String>,
) -> Result<Vec<String>> {
    const RESERVED_PARTS: [&str; 6] = [
        "[content_types].xml",
        "xl/workbook.xml",
        "xl/styles.xml",
        "xl/sharedstrings.xml",
        "xl/theme/theme1.xml",
        "xl/vbaproject.bin",
    ];
    let mut seen = HashSet::with_capacity(workbook_xml.sheets.sheets.len());
    let mut paths = Vec::with_capacity(workbook_xml.sheets.sheets.len());
    for sheet in &workbook_xml.sheets.sheets {
        let relationship = workbook_rels
            .relationships
            .iter()
            .find(|r| r.id == sheet.r_id && r.rel_type == rel_types::WORKSHEET)
            .ok_or_else(|| {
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
        if !package_paths.contains(&path) {
            return Err(Error::InvalidArgument(format!(
                "worksheet relationship target is missing from package: {path}"
            )));
        }
        if RESERVED_PARTS.contains(&folded.as_str())
            || folded.ends_with(".rels")
            || content_types.overrides.iter().any(|entry| {
                entry
                    .part_name
                    .trim_start_matches('/')
                    .eq_ignore_ascii_case(&path)
                    && entry.content_type != mime_types::WORKSHEET
            })
        {
            return Err(Error::InvalidArgument(format!(
                "worksheet relationship target is not a worksheet part: {path}"
            )));
        }
        if !seen.insert(folded) {
            return Err(Error::InvalidArgument(format!(
                "worksheet part is shared by multiple sheets: {path}"
            )));
        }
        paths.push(path);
    }
    Ok(paths)
}

/// Whether a relative or absolute target leaves the package root or uses a
/// URI scheme instead of a package part name.
/// Returns true when a relationship resolves inside the package: either the
/// TargetMode attribute is absent or it is explicitly "Internal".
fn relationship_target_is_internal(
    relationship: &sheetkit_xml::relationships::Relationship,
) -> bool {
    matches!(relationship.target_mode.as_deref(), None | Some("Internal"))
}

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

#[derive(Default)]
pub(super) struct RawSharedStringText {
    pub(super) plain: Option<String>,
    runs: Vec<String>,
}

enum SharedStringTextTarget {
    Plain,
    Run,
}

/// Deserialize an SST while retaining whitespace that quick-xml's serde
/// deserializer trims from text nodes.
pub(super) fn read_shared_strings_part<A: ArchiveAccess>(
    archive: &mut A,
    name: &str,
) -> Result<Option<Sst>> {
    let Some(bytes) = read_optional_part(archive, name, true, false)? else {
        return Ok(None);
    };
    deserialize_shared_strings_from_bytes(&bytes).map(Some)
}

fn deserialize_shared_strings<R: std::io::BufRead>(reader: R) -> Result<Sst> {
    xml_from_reader(reader).map_err(typed_xml_error)
}

fn restore_shared_string_text(mut sst: Sst, raw_items: Vec<RawSharedStringText>) -> Result<Sst> {
    if raw_items.len() != sst.items.len() {
        return Err(Error::XmlDeserialize(format!(
            "shared string item count mismatch: parsed {}, scanned {}",
            sst.items.len(),
            raw_items.len()
        )));
    }

    for (index, (item, raw)) in sst.items.iter_mut().zip(raw_items).enumerate() {
        match (&mut item.t, item.r.as_mut_slice(), raw.plain, raw.runs) {
            (Some(text), runs, Some(raw_text), raw_runs) if runs.len() == raw_runs.len() => {
                text.value = raw_text;
                for (run, raw_text) in runs.iter_mut().zip(raw_runs) {
                    run.t.value = raw_text;
                }
            }
            (None, runs, None, raw_runs) if runs.len() == raw_runs.len() => {
                for (run, raw_text) in runs.iter_mut().zip(raw_runs) {
                    run.t.value = raw_text;
                }
            }
            (None, [], None, raw_runs) if raw_runs.is_empty() => {}
            _ => {
                return Err(Error::XmlDeserialize(format!(
                    "shared string item {index} text shape mismatch"
                )));
            }
        }
    }

    Ok(sst)
}

pub(super) fn deserialize_shared_strings_from_bytes(bytes: &[u8]) -> Result<Sst> {
    #[cfg(test)]
    if FORCE_READER.with(std::cell::Cell::get) != ForcedReader::Auto {
        return deserialize_shared_strings_serde(bytes);
    }
    let options = sheetkit_xml::sst_reader::SstReadOptions {
        raw_text: shared_strings_need_raw_scan(bytes),
        event_buffer_limit: xml_event_buffer_limit(),
    };
    match sheetkit_xml::sst_reader::read_shared_strings(bytes, &options) {
        Ok(Some(sst)) => Ok(sst),
        // Shapes the direct reader leaves to serde, parsed from the same bytes.
        Ok(None) => deserialize_shared_strings_serde(bytes),
        Err(error) => Err(typed_xml_error(error)),
    }
}

/// Parse an SST with quick-xml's serde deserializer, then restore the exact
/// text of every item from a raw scan when the bytes need one.
fn deserialize_shared_strings_serde(bytes: &[u8]) -> Result<Sst> {
    // A byte slice is already buffered; wrapping it would only add copies.
    let sst = deserialize_shared_strings(bytes)?;
    if !shared_strings_need_raw_scan(bytes) {
        return Ok(sst);
    }
    let raw_items = scan_shared_string_text(bytes)?;
    restore_shared_string_text(sst, raw_items)
}

/// Whether the bytes contain `:space` or `<![CDATA[`, found in one pass.
///
/// Both markers hold a rare byte (`:` or `!`), so the bytes are tested in
/// fixed-size blocks for either one, a test the compiler vectorizes, and
/// only a block holding one is checked position by position.
pub(super) fn shared_strings_need_raw_scan(bytes: &[u8]) -> bool {
    const BLOCK: usize = 64;
    let (blocks, _) = bytes.as_chunks::<BLOCK>();
    let mut start = 0;
    for block in blocks {
        // A byte accumulator vectorizes; a `bool` one does not.
        let mut candidates = 0u8;
        for &byte in block {
            candidates |= u8::from(byte == b':') | u8::from(byte == b'!');
        }
        if candidates != 0 && (start..start + BLOCK).any(|index| raw_scan_marker_at(bytes, index)) {
            return true;
        }
        start += BLOCK;
    }
    (start..bytes.len()).any(|index| raw_scan_marker_at(bytes, index))
}

/// Whether a raw-scan marker has its rare byte at `index`: `:space`
/// starting there, or `<![CDATA[` with its `!` there.
fn raw_scan_marker_at(bytes: &[u8], index: usize) -> bool {
    const SPACE: &[u8] = b":space";
    const CDATA: &[u8] = b"<![CDATA[";
    match bytes[index] {
        b':' => bytes[index..].starts_with(SPACE),
        // Key on the rare `!` rather than the ubiquitous `<`.
        b'!' => index > 0 && bytes[index - 1..].starts_with(CDATA),
        _ => false,
    }
}

pub(super) fn scan_shared_string_text<R: std::io::BufRead>(
    reader: R,
) -> Result<Vec<RawSharedStringText>> {
    use quick_xml::events::Event;

    let mut reader = quick_xml::Reader::from_reader(reader);
    reader.config_mut().trim_text(false);
    let mut stack: Vec<Vec<u8>> = Vec::new();
    let mut items = Vec::new();
    let mut current_item: Option<RawSharedStringText> = None;
    let mut text_target: Option<SharedStringTextTarget> = None;
    let mut text_value = String::new();
    let mut buf = Vec::new();

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(start)) => {
                let name = start.local_name().as_ref().as_bytes().to_vec();
                let parent = stack.last().map(Vec::as_slice);
                if name.as_slice() == b"si" {
                    if current_item.is_some() {
                        return Err(Error::XmlDeserialize(
                            "nested shared string item".to_string(),
                        ));
                    }
                    current_item = Some(RawSharedStringText::default());
                } else if name.as_slice() == b"t" && current_item.is_some() {
                    text_target = match parent {
                        Some(b"si") => Some(SharedStringTextTarget::Plain),
                        Some(b"r") => Some(SharedStringTextTarget::Run),
                        _ => None,
                    };
                    text_value.clear();
                }
                stack.push(name);
            }
            Ok(Event::Empty(empty)) => {
                let name = empty.local_name();
                let parent = stack.last().map(Vec::as_slice);
                if name.as_ref() == "si" {
                    items.push(RawSharedStringText::default());
                } else if name.as_ref() == "t" {
                    if let Some(item) = current_item.as_mut() {
                        match parent {
                            Some(b"si") => item.plain = Some(String::new()),
                            Some(b"r") => item.runs.push(String::new()),
                            _ => {}
                        }
                    }
                }
            }
            Ok(Event::Text(text)) => {
                if text_target.is_some() {
                    text_value.push_str(&text.xml10_content());
                }
            }
            Ok(Event::GeneralRef(reference)) => {
                if text_target.is_some() {
                    crate::utils::push_general_ref(&mut text_value, &reference)
                        .map_err(|error| Error::XmlParse(error.to_string()))?;
                }
            }
            Ok(Event::CData(cdata)) => {
                if text_target.is_some() {
                    text_value.push_str(&cdata.xml10_content());
                }
            }
            Ok(Event::End(end)) => {
                let name = end.local_name();
                if name.as_ref() == "t" {
                    if let (Some(item), Some(target)) = (current_item.as_mut(), text_target.take())
                    {
                        let value =
                            sheetkit_xml::xstring::decode_owned(std::mem::take(&mut text_value));
                        match target {
                            SharedStringTextTarget::Plain => item.plain = Some(value),
                            SharedStringTextTarget::Run => item.runs.push(value),
                        }
                    }
                } else if name.as_ref() == "si" {
                    let item = current_item.take().ok_or_else(|| {
                        Error::XmlDeserialize("shared string end without start".to_string())
                    })?;
                    items.push(item);
                }
                stack.pop();
            }
            Ok(Event::Eof) => break,
            Ok(_) => {}
            Err(error) => return Err(Error::XmlParse(error.to_string())),
        }
        buf.clear();
    }

    if current_item.is_some() || text_target.is_some() {
        return Err(Error::XmlDeserialize(
            "unterminated shared string item".to_string(),
        ));
    }
    Ok(items)
}
