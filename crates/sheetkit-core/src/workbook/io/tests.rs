use super::atomic::{atomic_write_file_with_sync, SYNC_CALLS};
use super::open::{read_shared_strings_part, scan_shared_string_text};
use super::worksheet_emit::{
    extract_xml_attr, extract_xml_bool_attr, find_extension_list, markup_only,
    parse_worksheet_control_entries, replace_worksheet_controls, retained_extensions,
    PIVOT_SLICER_CACHES_EXT_URI,
};
use super::*;
use tempfile::TempDir;

#[test]
fn worksheet_hydration_charges_an_enclosing_element_budget() {
    let xml = format!(
        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\
         <cols>{}</cols><sheetData/></worksheet>",
        "<col min=\"1\" max=\"1\" width=\"9\"/>".repeat(100)
    );
    // Outside any open, the default parsed-element budget applies.
    let untrusted = OpenLimits::default();
    let events = Some(XML_EVENT_BUFFER_LIMIT);
    assert_eq!(
        deserialize_worksheet_xml(xml.as_bytes(), &untrusted, events)
            .unwrap()
            .cols
            .unwrap()
            .cols
            .len(),
        100
    );
    // A package-backed hydration enters its configured budget first,
    // and the worksheet parse charges that budget instead.
    let _scope = sheetkit_xml::element_budget::ElementBudgetScope::enter(16);
    let error = deserialize_worksheet_xml(xml.as_bytes(), &untrusted, events).unwrap_err();
    let metadata = error.resource_metadata().copied().unwrap();
    assert_eq!(metadata.limit(), 16);
    assert_eq!(
        metadata.dimension(),
        crate::resource::ResourceDimension::RetainedBytes
    );
}

#[test]
fn saved_entries_use_a_fixed_modification_time() {
    let workbook = Workbook::new();
    let current = zip::DateTime::from_date_and_time(2024, 5, 6, 7, 8, 10).unwrap();
    let options = SimpleFileOptions::default()
        .compression_method(CompressionMethod::Deflated)
        .last_modified_time(current);
    let saved = workbook
        .write_zip_archive_with_limits(
            std::io::Cursor::new(Vec::new()),
            options,
            None,
            crate::save::SaveLimits::default(),
        )
        .unwrap()
        .into_inner();
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(saved.as_slice())).unwrap();
    assert!(!archive.is_empty());
    for index in 0..archive.len() {
        let entry = archive.by_index(index).unwrap();
        assert_eq!(
            entry.last_modified(),
            Some(zip::DateTime::default()),
            "{}",
            entry.name()
        );
    }
    assert_eq!(saved, workbook.save_to_buffer().unwrap());
}

#[test]
fn known_slicer_extensions_are_removed_case_insensitively() {
    let contents = concat!(
        "<extLst>",
        "<ext uri=\"{bbe1a952-aa13-448e-aadc-164f8a28a991}\">",
        "<x14:slicerCaches/>",
        "</ext>",
        "<ext uri=\"{opaque}\"><opaque:payload/></ext>",
        "</extLst>"
    );

    let layout = find_extension_list(contents).unwrap();
    let remaining =
        retained_extensions(contents, &layout, &["BBE1A952-AA13-448E-AADC-164F8A28A991"]);

    assert!(!remaining.contains("slicerCaches"));
    assert!(remaining.contains("{opaque}"));
}

/// Parse `xml` to the end with the strict event reader, panicking on any
/// well-formedness error, and return the start or empty elements whose
/// local name is `local_name` together with their `r:id` values.
#[test]
fn markup_only_keeps_markup_after_bare_ampersand_text() {
    let xml = "<a>R & D</a><!-- <b/> --><c/>";
    let blanked = markup_only(xml);
    assert_eq!(blanked.len(), xml.len());
    assert!(blanked.contains("<a>R & D</a>"));
    assert!(!blanked.contains("<b/>"));
    assert!(blanked.ends_with("<c/>"));
}

fn strict_elements_with_rid(xml: &str, local_name: &str) -> Vec<Option<String>> {
    let mut reader = quick_xml::Reader::from_str(xml);
    let mut found = Vec::new();
    loop {
        match reader.read_event().unwrap() {
            quick_xml::events::Event::Start(element) | quick_xml::events::Event::Empty(element)
                if element.local_name().as_ref() == local_name =>
            {
                found.push(element.try_get_attribute("r:id").unwrap().map(|attribute| {
                    quick_xml::escape::unescape(&attribute.value)
                        .unwrap()
                        .into_owned()
                }));
            }
            quick_xml::events::Event::Eof => break,
            _ => {}
        }
    }
    found
}

/// Copy a package and append new entries.
fn add_zip_parts(buffer: &[u8], additions: &[(&str, &[u8])]) -> Vec<u8> {
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(buffer)).unwrap();
    let mut output = Vec::new();
    {
        let mut writer = zip::ZipWriter::new(std::io::Cursor::new(&mut output));
        let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
        for index in 0..archive.len() {
            let mut entry = archive.by_index(index).unwrap();
            let name = entry.name().to_string();
            let mut bytes = Vec::new();
            entry.read_to_end(&mut bytes).unwrap();
            writer.start_file(name, options).unwrap();
            writer.write_all(&bytes).unwrap();
        }
        for (name, bytes) in additions {
            writer.start_file(*name, options).unwrap();
            writer.write_all(bytes).unwrap();
        }
        writer.finish().unwrap();
    }
    output
}

const HOSTILE_SLICER_CACHE_REL: &str = concat!(
    "<Relationship Id=\"x&quot;/&gt;&lt;/x14:slicerCaches&gt;&lt;/ext&gt;&lt;/extLst&gt;",
    "&lt;definedNames&gt;&lt;definedName name=&quot;_xlnm.Auto_Open&quot;&gt;Sheet1!A1",
    "&lt;/definedName&gt;&lt;/definedNames&gt;&lt;extLst&gt;&lt;ext&gt;",
    "&lt;x14:slicerCaches&gt;&lt;x14:slicerCache r:id=&quot;y\" ",
    "Type=\"http://schemas.microsoft.com/office/2007/relationships/slicerCache\" ",
    "Target=\"slicerCaches/slicerCache1.xml\"/>"
);
const HOSTILE_SLICER_CACHE_ID: &str = concat!(
    "x\"/></x14:slicerCaches></ext></extLst>",
    "<definedNames><definedName name=\"_xlnm.Auto_Open\">Sheet1!A1",
    "</definedName></definedNames><extLst><ext>",
    "<x14:slicerCaches><x14:slicerCache r:id=\"y"
);
const SLICER_CACHE_PART: &[u8] = concat!(
    "<slicerCacheDefinition ",
    "xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" ",
    "name=\"Slicer_A\" sourceName=\"A\"/>"
)
.as_bytes();

/// Build a package whose workbook relationships carry one slicer-cache
/// relationship with `relationship` markup and whose workbook.xml ends
/// with `extension_list`.
fn workbook_with_slicer_cache(relationship: &str, extension_list: &str) -> Vec<u8> {
    let base = Workbook::new().save_to_buffer().unwrap();
    let rels = String::from_utf8(zip_part(&base, "xl/_rels/workbook.xml.rels"))
        .unwrap()
        .replacen(
            "</Relationships>",
            &format!("{relationship}</Relationships>"),
            1,
        );
    let workbook = String::from_utf8(zip_part(&base, "xl/workbook.xml"))
        .unwrap()
        .replacen("</workbook>", &format!("{extension_list}</workbook>"), 1);
    let rewritten = rewrite_zip_parts(
        &base,
        &[
            ("xl/_rels/workbook.xml.rels", Some(rels.into_bytes())),
            ("xl/workbook.xml", Some(workbook.into_bytes())),
        ],
    );
    add_zip_parts(
        &rewritten,
        &[("xl/slicerCaches/slicerCache1.xml", SLICER_CACHE_PART)],
    )
}

#[test]
fn many_known_slicer_extensions_are_filtered_in_one_pass() {
    // Every save of an untouched workbook with a slicer-cache
    // relationship filters the raw workbook extension list. The former
    // string surgery re-lowercased and re-scanned the whole list once
    // per removed entry (about 9 s in release builds at this size).
    let count = 100_000;
    let entry = "<ext uri=\"{BBE1A952-AA13-448E-AADC-164F8A28A991}\"></ext>";
    let extension_list = format!(
        "<extLst>{}<ext uri=\"{{opaque}}\"><keep xmlns=\"urn:keep\"/></ext></extLst>",
        entry.repeat(count)
    );
    let input = workbook_with_slicer_cache(
        concat!(
            "<Relationship Id=\"rId90\" ",
            "Type=\"http://schemas.microsoft.com/office/2007/relationships/slicerCache\" ",
            "Target=\"slicerCaches/slicerCache1.xml\"/>"
        ),
        &extension_list,
    );
    let workbook = Workbook::open_from_buffer(&input).unwrap();

    let started = std::time::Instant::now();
    let saved = workbook.save_to_buffer().unwrap();
    let elapsed = started.elapsed();

    let saved_workbook = String::from_utf8(zip_part(&saved, "xl/workbook.xml")).unwrap();
    assert_eq!(
        saved_workbook
            .to_ascii_lowercase()
            .matches("bbe1a952-aa13-448e-aadc-164f8a28a991")
            .count(),
        1,
        "only the regenerated slicer-cache extension remains"
    );
    assert!(saved_workbook.contains("<keep xmlns=\"urn:keep\"/>"));
    assert_eq!(
        strict_elements_with_rid(&saved_workbook, "slicerCache"),
        vec![Some("rId90".to_string())]
    );
    // Linear filtering takes well under a second even in debug builds;
    // the bound only guards against a return to per-entry rescans.
    assert!(
        elapsed < std::time::Duration::from_secs(30),
        "save took {elapsed:?}"
    );
}

#[test]
fn extension_list_layout_ignores_comments_cdata_and_nested_lists() {
    let xml = concat!(
        "<worksheet><conditionalFormatting><cfRule><extLst>",
        "<ext uri=\"{nested}\"/></extLst></cfRule></conditionalFormatting>",
        "<extLst><!-- </extLst><ext uri=\"{BBE1A952-AA13-448E-AADC-164F8A28A991}\"> -->",
        "<![CDATA[</extLst>]]>",
        "<ext uri=\"{bbe1a952-aa13-448e-aadc-164f8a28a991}\"><a>&lt;/ext&gt;</a></ext>",
        "<ext uri=\"{opaque}\" note=\"&lt;/extLst&gt;\"/>",
        "</extLst></worksheet>"
    );

    let layout = find_extension_list(xml).unwrap();
    let uris: Vec<&str> = layout
        .children
        .iter()
        .map(|(_, uri)| uri.as_str())
        .collect();
    assert_eq!(
        uris,
        vec!["{bbe1a952-aa13-448e-aadc-164f8a28a991}", "{opaque}"]
    );
    let retained = retained_extensions(xml, &layout, &[PIVOT_SLICER_CACHES_EXT_URI]);
    assert_eq!(
        retained,
        concat!(
            "<!-- </extLst><ext uri=\"{BBE1A952-AA13-448E-AADC-164F8A28A991}\"> -->",
            "<![CDATA[</extLst>]]>",
            "<ext uri=\"{opaque}\" note=\"&lt;/extLst&gt;\"/>"
        )
    );

    let fragment = "<extLst><ext uri=\"{opaque}\"><x/></ext></extLst>";
    let layout = find_extension_list(fragment).unwrap();
    assert_eq!(
        &fragment[layout.contents],
        "<ext uri=\"{opaque}\"><x/></ext>"
    );
}

#[test]
fn worksheet_extension_comment_does_not_cut_saved_extension_list() {
    // A comment containing </extLst> in the retained worksheet
    // extension list must not truncate the list written on save.
    let mut workbook = Workbook::new();
    workbook
        .set_cell_value("Sheet1", "A1", CellValue::String("Status".to_string()))
        .unwrap();
    workbook
        .set_cell_value("Sheet1", "A2", CellValue::String("Open".to_string()))
        .unwrap();
    workbook
        .add_table(
            "Sheet1",
            &crate::table::TableConfig {
                name: "Table1".to_string(),
                display_name: "Table1".to_string(),
                range: "A1:A2".to_string(),
                columns: vec![crate::table::TableColumn {
                    name: "Status".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                }],
                ..crate::table::TableConfig::default()
            },
        )
        .unwrap();
    workbook
        .add_slicer(
            "Sheet1",
            &crate::slicer::SlicerConfig {
                name: "StatusFilter".to_string(),
                cell: "C1".to_string(),
                table_name: "Table1".to_string(),
                column_name: "Status".to_string(),
                caption: None,
                style: None,
                width: None,
                height: None,
                show_caption: None,
                column_count: None,
            },
        )
        .unwrap();
    let base = workbook.save_to_buffer().unwrap();
    let sheet = String::from_utf8(zip_part(&base, "xl/worksheets/sheet1.xml"))
        .unwrap()
        .replacen(
            "<extLst>",
            concat!(
                "<extLst><!-- </extLst> -->",
                "<ext uri=\"{11111111-1111-1111-1111-111111111111}\">",
                "<keep xmlns=\"urn:keep\"/></ext>"
            ),
            1,
        );
    let input = rewrite_zip_parts(
        &base,
        &[("xl/worksheets/sheet1.xml", Some(sheet.into_bytes()))],
    );

    let saved = Workbook::open_from_buffer(&input)
        .unwrap()
        .save_to_buffer()
        .unwrap();

    let saved_sheet = String::from_utf8(zip_part(&saved, "xl/worksheets/sheet1.xml")).unwrap();
    assert_eq!(strict_elements_with_rid(&saved_sheet, "slicer").len(), 1);
    assert!(saved_sheet.contains("<!-- </extLst> -->"));
    assert!(saved_sheet.contains("<keep xmlns=\"urn:keep\"/>"));
}

#[test]
fn workbook_slicer_cache_relationship_id_is_escaped_on_save() {
    // A relationship Id from the opened file must stay
    // an attribute value in the regenerated workbook extension list.
    let input = workbook_with_slicer_cache(HOSTILE_SLICER_CACHE_REL, "");

    let saved = Workbook::open_from_buffer(&input)
        .unwrap()
        .save_to_buffer()
        .unwrap();

    let saved_workbook = String::from_utf8(zip_part(&saved, "xl/workbook.xml")).unwrap();
    assert_eq!(
        strict_elements_with_rid(&saved_workbook, "slicerCache"),
        vec![Some(HOSTILE_SLICER_CACHE_ID.to_string())]
    );
    assert!(strict_elements_with_rid(&saved_workbook, "definedNames").is_empty());
}

#[test]
fn worksheet_slicer_relationship_id_is_escaped_on_save() {
    // The same for x14:slicer in the worksheet.
    let hostile_id = "x\"/></x14:slicerList></ext></extLst><hyperlinks/><extLst><ext><x14:slicerList><x14:slicer r:id=\"y";
    let base = Workbook::new().save_to_buffer().unwrap();
    let rels = format!(
        concat!(
            "<Relationships ",
            "xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">",
            "<Relationship Id=\"{}\" ",
            "Type=\"http://schemas.microsoft.com/office/2007/relationships/slicer\" ",
            "Target=\"../slicers/slicer1.xml\"/></Relationships>"
        ),
        quick_xml::escape::escape(hostile_id)
    );
    let slicer = concat!(
        "<slicers xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">",
        "<slicer name=\"S\" cache=\"Slicer_A\" caption=\"S\" rowHeight=\"241300\"/>",
        "</slicers>"
    );
    let input = add_zip_parts(
        &base,
        &[
            ("xl/worksheets/_rels/sheet1.xml.rels", rels.as_bytes()),
            ("xl/slicers/slicer1.xml", slicer.as_bytes()),
        ],
    );

    let saved = Workbook::open_from_buffer(&input)
        .unwrap()
        .save_to_buffer()
        .unwrap();

    let saved_sheet = String::from_utf8(zip_part(&saved, "xl/worksheets/sheet1.xml")).unwrap();
    assert_eq!(
        strict_elements_with_rid(&saved_sheet, "slicer"),
        vec![Some(hostile_id.to_string())]
    );
    assert!(strict_elements_with_rid(&saved_sheet, "hyperlinks").is_empty());
}

#[test]
fn retained_control_entries_are_unescaped_once() {
    let sheet = concat!(
        "<worksheet><controls>",
        "<!-- <control shapeId=\"1030\" r:id=\"rId9\" name=\"Hidden\"/> -->",
        "<control shapeId=\"1025\" r:id=\"rId3\" name=\"A&amp;B\"/>",
        "</controls></worksheet>"
    );

    let entries = parse_worksheet_control_entries(sheet).unwrap();
    assert_eq!(entries, vec![(1025, "rId3".to_string(), "A&B".to_string())]);

    let rewritten = replace_worksheet_controls(sheet.to_string(), &entries).unwrap();
    assert!(rewritten.contains("name=\"A&amp;B\""), "{rewritten}");
    assert_eq!(
        parse_worksheet_control_entries(&rewritten).unwrap(),
        entries
    );
}

#[test]
fn adding_a_slicer_merges_existing_workbook_and_sheet_extensions() {
    let mut workbook = Workbook::new();
    workbook
        .add_table(
            "Sheet1",
            &crate::table::TableConfig {
                name: "Table1".to_string(),
                display_name: "Table1".to_string(),
                range: "A1:B3".to_string(),
                columns: vec![
                    crate::table::TableColumn {
                        name: "Status".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                    crate::table::TableColumn {
                        name: "Value".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                ],
                ..crate::table::TableConfig::default()
            },
        )
        .unwrap();
    let base = workbook.save_to_buffer().unwrap();
    let workbook_xml = String::from_utf8(zip_part(&base, "xl/workbook.xml"))
        .unwrap()
        .replacen(
            "</workbook>",
            concat!(
                "<extLst>",
                "<ext uri=\"{opaque-workbook}\">",
                "<opaque:payload xmlns:opaque=\"urn:sheetkit:workbook\"/>",
                "</ext>",
                "<ext uri=\"{bbe1a952-aa13-448e-aadc-164f8a28a991}\">",
                "<x14:slicerCaches xmlns:x14=\"",
                "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
                "\"/>",
                "</ext>",
                "</extLst></workbook>"
            ),
            1,
        );
    let sheet_xml = String::from_utf8(zip_part(&base, "xl/worksheets/sheet1.xml"))
        .unwrap()
        .replacen(
            "</worksheet>",
            concat!(
                "<extLst>",
                "<ext uri=\"{opaque-sheet}\">",
                "<opaque:payload xmlns:opaque=\"urn:sheetkit:sheet\"/>",
                "</ext>",
                "<ext uri=\"{a8765ba9-456a-4dab-b4f3-acf838c121de}\">",
                "<x14:slicerList xmlns:x14=\"",
                "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
                "\"/>",
                "</ext>",
                "</extLst></worksheet>"
            ),
            1,
        );
    let input = rewrite_zip_parts(
        &base,
        &[
            ("xl/workbook.xml", Some(workbook_xml.into_bytes())),
            ("xl/worksheets/sheet1.xml", Some(sheet_xml.into_bytes())),
        ],
    );
    let options = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let mut opened = Workbook::open_from_buffer_with_options(&input, &options).unwrap();

    opened
        .add_slicer(
            "Sheet1",
            &crate::slicer::SlicerConfig {
                name: "StatusFilter".to_string(),
                cell: "D1".to_string(),
                table_name: "Table1".to_string(),
                column_name: "Status".to_string(),
                caption: None,
                style: None,
                width: None,
                height: None,
                show_caption: None,
                column_count: None,
            },
        )
        .unwrap();
    let saved = opened.save_to_buffer().unwrap();
    let saved_workbook = String::from_utf8(zip_part(&saved, "xl/workbook.xml")).unwrap();
    let saved_sheet = String::from_utf8(zip_part(&saved, "xl/worksheets/sheet1.xml")).unwrap();

    assert!(saved_workbook.contains("urn:sheetkit:workbook"));
    assert!(saved_sheet.contains("urn:sheetkit:sheet"));
    assert_eq!(saved_workbook.matches("<extLst>").count(), 1);
    assert_eq!(saved_sheet.matches("<extLst>").count(), 1);
    // Table-backed caches belong in the x15 extension; the stale pivot
    // extension from the source is replaced, not duplicated.
    assert_eq!(saved_workbook.matches("<x14:slicerCaches").count(), 0);
    assert_eq!(saved_workbook.matches("<x15:slicerCaches").count(), 1);
    assert_eq!(saved_sheet.matches("<x14:slicerList").count(), 1);
    assert!(saved_sheet.contains("3A4CF648-6AED-40f4-86FF-DC5316D8AED3"));
    assert!(!saved_sheet
        .to_ascii_lowercase()
        .contains("a8765ba9-456a-4dab-b4f3-acf838c121de"));
}

fn zip_part(buffer: &[u8], name: &str) -> Vec<u8> {
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(buffer)).unwrap();
    let mut bytes = Vec::new();
    archive
        .by_name(name)
        .unwrap()
        .read_to_end(&mut bytes)
        .unwrap();
    bytes
}

fn zip_entry_count(buffer: &[u8], name: &str) -> usize {
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(buffer)).unwrap();
    (0..archive.len())
        .filter(|index| archive.by_index(*index).unwrap().name() == name)
        .count()
}

fn assert_all_package_targets_exist(buffer: &[u8]) {
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(buffer)).unwrap();
    let names: HashSet<String> = (0..archive.len())
        .map(|index| archive.by_index(index).unwrap().name().to_string())
        .collect();
    let content_types: ContentTypes = {
        let mut xml = String::new();
        archive
            .by_name("[Content_Types].xml")
            .unwrap()
            .read_to_string(&mut xml)
            .unwrap();
        xml_from_str(&xml).unwrap()
    };
    for entry in content_types.overrides {
        let path = entry.part_name.trim_start_matches('/');
        if matches!(
            path,
            "docProps/core.xml" | "docProps/app.xml" | "docProps/custom.xml"
        ) && !names.contains(path)
        {
            continue;
        }
        assert!(
            names.contains(path),
            "content type target missing: {}",
            entry.part_name
        );
    }

    let relationship_paths: Vec<String> = names
        .iter()
        .filter(|name| name.ends_with(".rels"))
        .cloned()
        .collect();
    for relationship_path in relationship_paths {
        let relationships: Relationships = {
            let mut xml = String::new();
            archive
                .by_name(&relationship_path)
                .unwrap()
                .read_to_string(&mut xml)
                .unwrap();
            xml_from_str(&xml).unwrap()
        };
        let owner = if relationship_path == "_rels/.rels" {
            String::new()
        } else {
            let (directory, filename) = relationship_path.rsplit_once("/_rels/").unwrap();
            format!("{directory}/{}", filename.trim_end_matches(".rels"))
        };
        for relationship in relationships.relationships {
            if relationship.target_mode.as_deref() == Some("External") {
                continue;
            }
            let target = resolve_relationship_target(&owner, &relationship.target);
            if relationship_path == "_rels/.rels"
                && matches!(
                    relationship.rel_type.as_str(),
                    rel_types::CORE_PROPERTIES
                        | rel_types::EXTENDED_PROPERTIES
                        | rel_types::CUSTOM_PROPERTIES
                )
                && !names.contains(&target)
            {
                continue;
            }
            assert!(
                names.contains(&target),
                "relationship target missing: {relationship_path} -> {target}"
            );
        }
    }
}

fn rewrite_zip_parts(buffer: &[u8], replacements: &[(&str, Option<Vec<u8>>)]) -> Vec<u8> {
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(buffer)).unwrap();
    let mut output = Vec::new();
    {
        let mut writer = zip::ZipWriter::new(std::io::Cursor::new(&mut output));
        let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
        for index in 0..archive.len() {
            let mut entry = archive.by_index(index).unwrap();
            let name = entry.name().to_string();
            let replacement = replacements
                .iter()
                .find(|(path, _)| *path == name)
                .map(|(_, value)| value);
            if matches!(replacement, Some(None)) {
                continue;
            }
            let mut bytes = Vec::new();
            entry.read_to_end(&mut bytes).unwrap();
            let bytes = replacement.and_then(Option::as_ref).unwrap_or(&bytes);
            writer.start_file(name, options).unwrap();
            writer.write_all(bytes).unwrap();
        }
        writer.finish().unwrap();
    }
    output
}

fn workbook_with_chart_buffer() -> Vec<u8> {
    use crate::chart::{ChartConfig, ChartSeries, ChartType};

    let mut workbook = Workbook::new();
    workbook.new_sheet("Sheet2").unwrap();
    workbook
        .add_chart(
            "Sheet1",
            "E2",
            "L15",
            &ChartConfig {
                chart_type: ChartType::Col,
                title: Some("Preserved chart".to_string()),
                series: vec![ChartSeries {
                    name: "Values".to_string(),
                    categories: "Sheet1!$A$1:$A$3".to_string(),
                    values: "Sheet1!$B$1:$B$3".to_string(),
                    x_values: None,
                    bubble_sizes: None,
                }],
                show_legend: true,
                view_3d: None,
            },
        )
        .unwrap();
    workbook.save_to_buffer().unwrap()
}

fn opaque_graph_buffer() -> (Vec<u8>, Vec<u8>, Vec<u8>, Vec<u8>) {
    let base = workbook_with_chart_buffer();

    let chart = String::from_utf8(zip_part(&base, "xl/charts/chart1.xml")).unwrap();
    let chart = chart.replacen(
        "xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"",
        "xmlns:c='http://schemas.openxmlformats.org/drawingml/2006/chart'",
        1,
    );
    assert!(chart.contains("xmlns:c='"));

    let drawing = String::from_utf8(zip_part(&base, "xl/drawings/drawing1.xml")).unwrap();
    let drawing = drawing.replacen(
        "xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\"",
        "xmlns:xdr='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'",
        1,
    );
    assert!(drawing.contains("xmlns:xdr='"));
    if let Err(error) = deserialize_xml_bytes::<WsDr>(drawing.as_bytes()) {
        panic!("opaque drawing must remain partially parseable: {error}");
    }

    let drawing_rels = String::from_utf8(zip_part(&base, "xl/drawings/_rels/drawing1.xml.rels"))
        .unwrap()
        .replacen(
            "</Relationships>",
            "<!--preserve-this-comment--></Relationships>",
            1,
        );

    let chart = chart.into_bytes();
    let drawing = drawing.into_bytes();
    let drawing_rels = drawing_rels.into_bytes();
    let rewritten = rewrite_zip_parts(
        &base,
        &[
            ("xl/charts/chart1.xml", Some(chart.clone())),
            ("xl/drawings/drawing1.xml", Some(drawing.clone())),
            (
                "xl/drawings/_rels/drawing1.xml.rels",
                Some(drawing_rels.clone()),
            ),
        ],
    );
    (rewritten, chart, drawing, drawing_rels)
}

fn unsupported_graph_buffer() -> (Vec<u8>, Vec<u8>, Vec<u8>) {
    let base = workbook_with_chart_buffer();
    let chart = String::from_utf8(zip_part(&base, "xl/charts/chart1.xml")).unwrap();
    let chart = chart.replacen(
        "</c:barChart>",
        "<c:dLbls><c:showVal val=\"1\"/></c:dLbls></c:barChart>",
        1,
    );
    let chart = chart.replacen(
        "</c:plotArea>",
        concat!(
            "<c:dateAx><c:axId val=\"9001\"/></c:dateAx>",
            "<c:valAx><c:axId val=\"9002\"/></c:valAx>",
            "<c:spPr><a:solidFill xmlns:a=\"http://schemas.openxmlformats.org/",
            "drawingml/2006/main\"><a:srgbClr val=\"123456\"/></a:solidFill></c:spPr>",
            "</c:plotArea>"
        ),
        1,
    );

    let drawing = String::from_utf8(zip_part(&base, "xl/drawings/drawing1.xml")).unwrap();
    let drawing = drawing.replacen(
        "<xdr:twoCellAnchor>",
        "<xdr:twoCellAnchor editAs=\"oneCell\">",
        1,
    );
    let drawing = drawing.replacen(
        "</xdr:twoCellAnchor>",
        concat!(
            "<xdr:cxnSp/><xdr:grpSp/>",
            "</xdr:twoCellAnchor>",
            "<xdr:absoluteAnchor><xdr:pos x=\"0\" y=\"0\"/>",
            "<xdr:ext cx=\"1\" cy=\"1\"/><xdr:sp/></xdr:absoluteAnchor>"
        ),
        1,
    );

    let chart = chart.into_bytes();
    let drawing = drawing.into_bytes();
    let rewritten = rewrite_zip_parts(
        &base,
        &[
            ("xl/charts/chart1.xml", Some(chart.clone())),
            ("xl/drawings/drawing1.xml", Some(drawing.clone())),
        ],
    );
    (rewritten, chart, drawing)
}

fn assert_canonical_sst_metadata(buffer: &[u8]) {
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(buffer)).unwrap();
    let content_types: ContentTypes = read_xml_part(&mut archive, "[Content_Types].xml").unwrap();
    let relationships: Relationships =
        read_xml_part(&mut archive, "xl/_rels/workbook.xml.rels").unwrap();
    assert_eq!(
        content_types
            .overrides
            .iter()
            .filter(|entry| {
                entry.part_name == "/xl/sharedStrings.xml"
                    && entry.content_type == mime_types::SHARED_STRINGS
            })
            .count(),
        1
    );
    assert_eq!(
        relationships
            .relationships
            .iter()
            .filter(|relationship| {
                relationship.rel_type == rel_types::SHARED_STRINGS
                    && relationship.target == "sharedStrings.xml"
            })
            .count(),
        1
    );
}

#[test]
fn test_extract_xml_attr() {
    let xml = r#"<tag type="column" markers="1" weight="2.5">"#;
    assert_eq!(extract_xml_attr(xml, "type"), Some("column".to_string()));
    assert_eq!(extract_xml_attr(xml, "markers"), Some("1".to_string()));
    assert_eq!(extract_xml_attr(xml, "weight"), Some("2.5".to_string()));
    assert_eq!(extract_xml_attr(xml, "missing"), None);
    // Single-quoted attributes
    let xml2 = "<tag name='hello'>";
    assert_eq!(extract_xml_attr(xml2, "name"), Some("hello".to_string()));
}

#[test]
fn test_extract_xml_bool_attr() {
    let xml = r#"<tag markers="1" hidden="0" visible="true">"#;
    assert!(extract_xml_bool_attr(xml, "markers"));
    assert!(!extract_xml_bool_attr(xml, "hidden"));
    assert!(extract_xml_bool_attr(xml, "visible"));
    assert!(!extract_xml_bool_attr(xml, "missing"));
}

#[test]
fn commented_sparkline_groups_are_not_parsed_or_promoted() {
    let mut workbook = Workbook::new();
    workbook
        .add_sparkline(
            "Sheet1",
            &crate::sparkline::SparklineConfig::new("Sheet1!A1:A3", "B1"),
        )
        .unwrap();
    let base = workbook.save_to_buffer().unwrap();
    let sheet = String::from_utf8(zip_part(&base, "xl/worksheets/sheet1.xml"))
        .unwrap()
        .replacen(
            "</x14:sparklineGroups>",
            concat!(
                "<!-- <x14:sparklineGroup type=\"column\"><x14:sparklines><x14:sparkline>",
                "<xm:f>Sheet1!C1:C3</xm:f><xm:sqref>D1</xm:sqref>",
                "</x14:sparkline></x14:sparklines></x14:sparklineGroup> -->",
                "<![CDATA[<x14:sparklineGroup><x14:sparkline><xm:f>Sheet1!C1:C3</xm:f>",
                "<xm:sqref>D2</xm:sqref></x14:sparkline></x14:sparklineGroup>]]>",
                "</x14:sparklineGroups>"
            ),
            1,
        );
    let input = rewrite_zip_parts(
        &base,
        &[("xl/worksheets/sheet1.xml", Some(sheet.into_bytes()))],
    );

    let mut opened = Workbook::open_from_buffer(&input).unwrap();
    let sparklines = opened.get_sparklines("Sheet1").unwrap();
    assert_eq!(sparklines.len(), 1);
    assert_eq!(sparklines[0].location, "B1");

    opened
        .add_sparkline(
            "Sheet1",
            &crate::sparkline::SparklineConfig::new("Sheet1!A1:A3", "E1"),
        )
        .unwrap();
    let saved = opened.save_to_buffer().unwrap();
    let saved_sheet = String::from_utf8(zip_part(&saved, "xl/worksheets/sheet1.xml")).unwrap();
    assert_eq!(
        strict_elements_with_rid(&saved_sheet, "sparklineGroup").len(),
        2,
        "{saved_sheet}"
    );
}

#[test]
fn test_new_workbook_has_sheet1() {
    let wb = Workbook::new();
    assert_eq!(wb.sheet_names(), vec!["Sheet1"]);
}

#[test]
fn test_new_workbook_writes_interop_workbook_defaults() {
    let wb = Workbook::new();
    let buf = wb.save_to_buffer().unwrap();

    let cursor = std::io::Cursor::new(buf);
    let mut archive = zip::ZipArchive::new(cursor).unwrap();
    let mut workbook_xml = String::new();
    std::io::Read::read_to_string(
        &mut archive.by_name("xl/workbook.xml").unwrap(),
        &mut workbook_xml,
    )
    .unwrap();

    assert!(workbook_xml.contains("<fileVersion"));
    assert!(workbook_xml.contains("appName=\"xl\""));
    assert!(workbook_xml.contains("lastEdited=\"7\""));
    assert!(workbook_xml.contains("lowestEdited=\"7\""));
    assert!(workbook_xml.contains("rupBuild=\"27425\""));

    assert!(workbook_xml.contains("<workbookPr"));
    assert!(workbook_xml.contains("defaultThemeVersion=\"166925\""));

    assert!(workbook_xml.contains("<bookViews>"));
    assert!(workbook_xml.contains("<workbookView"));
    assert!(workbook_xml.contains("activeTab=\"0\""));
    assert!(!workbook_xml.contains("xWindow="));
    assert!(!workbook_xml.contains("yWindow="));
    assert!(!workbook_xml.contains("windowWidth="));
    assert!(!workbook_xml.contains("windowHeight="));
}

#[test]
fn test_new_workbook_save_creates_file() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("test.xlsx");
    let wb = Workbook::new();
    wb.save(&path).unwrap();
    assert!(path.exists());
}

#[test]
fn test_save_and_open_roundtrip() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("roundtrip.xlsx");

    let wb = Workbook::new();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(wb2.sheet_names(), vec!["Sheet1"]);
}

#[test]
fn test_saved_file_is_valid_zip() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("valid.xlsx");
    let wb = Workbook::new();
    wb.save(&path).unwrap();

    // Verify it's a valid ZIP with expected entries
    let file = std::fs::File::open(&path).unwrap();
    let mut archive = zip::ZipArchive::new(file).unwrap();

    let expected_files = [
        "[Content_Types].xml",
        "_rels/.rels",
        "xl/workbook.xml",
        "xl/_rels/workbook.xml.rels",
        "xl/worksheets/sheet1.xml",
        "xl/styles.xml",
        "xl/sharedStrings.xml",
    ];

    for name in &expected_files {
        assert!(archive.by_name(name).is_ok(), "Missing ZIP entry: {}", name);
    }
}

#[test]
fn test_open_nonexistent_file_returns_error() {
    let result = Workbook::open("/nonexistent/path.xlsx");
    assert!(result.is_err());
}

#[test]
fn test_saved_xml_has_declarations() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("decl.xlsx");
    let wb = Workbook::new();
    wb.save(&path).unwrap();

    let file = std::fs::File::open(&path).unwrap();
    let mut archive = zip::ZipArchive::new(file).unwrap();

    let mut content = String::new();
    std::io::Read::read_to_string(
        &mut archive.by_name("[Content_Types].xml").unwrap(),
        &mut content,
    )
    .unwrap();
    assert!(content.starts_with("<?xml"));
}

#[test]
fn test_default_trait() {
    let wb = Workbook::default();
    assert_eq!(wb.sheet_names(), vec!["Sheet1"]);
}

#[test]
fn test_serialize_xml_helper() {
    let ct = ContentTypes::default();
    let xml = serialize_xml(&ct).unwrap();
    assert!(xml.starts_with("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"));
    assert!(xml.contains("<Types"));
}

#[test]
fn test_save_to_buffer_and_open_from_buffer_roundtrip() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("Hello".to_string()))
        .unwrap();
    wb.set_cell_value("Sheet1", "B2", CellValue::Number(42.0))
        .unwrap();

    let buf = wb.save_to_buffer().unwrap();
    assert!(!buf.is_empty());

    let wb2 = Workbook::open_from_buffer(&buf).unwrap();
    assert_eq!(wb2.sheet_names(), vec!["Sheet1"]);
    assert_eq!(
        wb2.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("Hello".to_string())
    );
    assert_eq!(
        wb2.get_cell_value("Sheet1", "B2").unwrap(),
        CellValue::Number(42.0)
    );
}

#[test]
fn test_save_to_buffer_produces_valid_zip() {
    let wb = Workbook::new();
    let buf = wb.save_to_buffer().unwrap();

    let cursor = std::io::Cursor::new(buf);
    let mut archive = zip::ZipArchive::new(cursor).unwrap();

    let expected_files = [
        "[Content_Types].xml",
        "_rels/.rels",
        "xl/workbook.xml",
        "xl/_rels/workbook.xml.rels",
        "xl/worksheets/sheet1.xml",
        "xl/styles.xml",
        "xl/sharedStrings.xml",
    ];

    for name in &expected_files {
        assert!(archive.by_name(name).is_ok(), "Missing ZIP entry: {}", name);
    }
}

#[test]
fn test_save_adds_canonical_sst_metadata_to_inline_string_package() {
    let base = Workbook::new().save_to_buffer().unwrap();
    let mut content_types: ContentTypes = {
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(&base)).unwrap();
        read_xml_part(&mut archive, "[Content_Types].xml").unwrap()
    };
    content_types
        .overrides
        .retain(|entry| entry.part_name != "/xl/sharedStrings.xml");
    let mut workbook_rels: Relationships = {
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(&base)).unwrap();
        read_xml_part(&mut archive, "xl/_rels/workbook.xml.rels").unwrap()
    };
    workbook_rels
        .relationships
        .retain(|relationship| relationship.rel_type != rel_types::SHARED_STRINGS);
    let worksheet = String::from_utf8(zip_part(&base, "xl/worksheets/sheet1.xml"))
        .unwrap()
        .replace(
            "<sheetData/>",
            "<sheetData><row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>Inline</t></is></c></row></sheetData>",
        );
    let input = rewrite_zip_parts(
        &base,
        &[
            ("xl/sharedStrings.xml", None),
            (
                "[Content_Types].xml",
                Some(serialize_xml(&content_types).unwrap().into_bytes()),
            ),
            (
                "xl/_rels/workbook.xml.rels",
                Some(serialize_xml(&workbook_rels).unwrap().into_bytes()),
            ),
            ("xl/worksheets/sheet1.xml", Some(worksheet.into_bytes())),
        ],
    );

    let mut workbook = Workbook::open_from_buffer(&input).unwrap();
    workbook
        .set_cell_value("Sheet1", "B1", CellValue::String("Shared".to_string()))
        .unwrap();
    let first = workbook.save_to_buffer().unwrap();
    assert_canonical_sst_metadata(&first);
    let reopened = Workbook::open_from_buffer(&first).unwrap();
    let second = reopened.save_to_buffer().unwrap();
    assert_canonical_sst_metadata(&second);
    assert_eq!(zip_entry_count(&second, "xl/sharedStrings.xml"), 1);
    let reopened_second = Workbook::open_from_buffer(&second).unwrap();
    assert_eq!(
        reopened_second.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("Inline".to_string())
    );
    assert_eq!(
        reopened_second.get_cell_value("Sheet1", "B1").unwrap(),
        CellValue::String("Shared".to_string())
    );
}

#[test]
fn test_deserialize_shared_strings_preserves_text_exactly() {
    let xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="3" uniqueCount="3">
  <si><t xml:space="preserve">  plain&#9;line&#10;&amp;  </t></si>
  <si><t xml:space="preserve"> direct </t><r><rPr><b/></rPr><t xml:space="preserve"> rich </t></r><r><t><![CDATA[tail  ]]></t></r></si>
  <si><t>entity &lt;value&gt;</t></si>
</sst>"#;
    let sst = deserialize_shared_strings_from_bytes(xml).unwrap();
    assert_eq!(sst.items[0].t.as_ref().unwrap().value, "  plain\tline\n&  ");
    assert_eq!(sst.items[1].t.as_ref().unwrap().value, " direct ");
    assert_eq!(sst.items[1].r[0].t.value, " rich ");
    assert_eq!(sst.items[1].r[1].t.value, "tail  ");
    assert!(sst.items[1].r[0].r_pr.as_ref().unwrap().b.is_some());
    assert_eq!(sst.items[2].t.as_ref().unwrap().value, "entity <value>");
}

#[test]
fn shared_string_raw_scan_fast_path_preserves_signaled_text() {
    let ordinary = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>ordinary text</t></si><si><r><t>rich text</t></r></si></sst>"#;
    assert!(!shared_strings_need_raw_scan(ordinary));
    let ordinary_sst = deserialize_shared_strings_from_bytes(ordinary).unwrap();
    assert_eq!(
        ordinary_sst.items[0].t.as_ref().unwrap().value,
        "ordinary text"
    );
    assert_eq!(ordinary_sst.items[1].r[0].t.value, "rich text");

    let single_quoted = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><x:t xml:space='preserve' xmlns:x="urn:test">  kept  </x:t></si></sst>"#;
    assert!(shared_strings_need_raw_scan(single_quoted));
    let single_quoted_sst = deserialize_shared_strings_from_bytes(single_quoted).unwrap();
    assert_eq!(
        single_quoted_sst.items[0].t.as_ref().unwrap().value,
        "  kept  "
    );

    let cdata = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t><![CDATA[  cdata  ]]></t></si></sst>"#;
    assert!(shared_strings_need_raw_scan(cdata));
    let cdata_sst = deserialize_shared_strings_from_bytes(cdata).unwrap();
    assert_eq!(cdata_sst.items[0].t.as_ref().unwrap().value, "  cdata  ");
}

#[test]
fn shared_string_raw_scan_matches_substring_search_at_boundaries() {
    let reference = |bytes: &[u8]| {
        [b":space".as_slice(), b"<![CDATA[".as_slice()]
            .iter()
            .any(|marker| bytes.windows(marker.len()).any(|window| window == *marker))
    };
    let cases: [&[u8]; 14] = [
        b"",
        b":space",
        b"<![CDATA[",
        b"x:spac",
        b"<![CDATA",
        b"!",
        b"!<![CDATA[",
        b"<<![CDATA[x",
        b"<!-- c --><!DOCTYPE>",
        b"::space",
        b"a:b:space",
        b"<t>12:30</t>",
        b"<![cdata[",
        b":SPACE",
    ];
    for case in cases {
        assert_eq!(
            shared_strings_need_raw_scan(case),
            reference(case),
            "{:?}",
            String::from_utf8_lossy(case)
        );
    }
}

/// The raw-scan decision as it was before the block filter.
fn previous_shared_strings_need_raw_scan(bytes: &[u8]) -> bool {
    const SPACE: &[u8] = b":space";
    const CDATA: &[u8] = b"<![CDATA[";
    bytes.iter().enumerate().any(|(index, &byte)| match byte {
        b':' => bytes[index..].starts_with(SPACE),
        // Key on the rare `!` rather than the ubiquitous `<`.
        b'!' => index > 0 && bytes[index - 1..].starts_with(CDATA),
        _ => false,
    })
}

#[test]
fn shared_string_raw_scan_matches_previous_scan() {
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../..");
    let mut inputs: Vec<Vec<u8>> = Vec::new();
    let mut packages = Vec::new();
    for directory in [
        root.join("benchmarks/node/fixtures"),
        root.join("crates/sheetkit-core/tests/fixtures"),
        root.join("crates/sheetkit-core/tests/fixtures/encryption/msoffcrypto-tool-v6.0.0"),
    ] {
        let Ok(entries) = std::fs::read_dir(&directory) else {
            continue;
        };
        for entry in entries {
            let path = entry.unwrap().path();
            if path
                .extension()
                .is_some_and(|extension| extension == "xlsx")
            {
                packages.push(path);
            }
        }
    }
    packages.sort();
    let mut parts = 0usize;
    for path in &packages {
        let Ok(mut archive) = zip::ZipArchive::new(std::fs::File::open(path).unwrap()) else {
            continue;
        };
        for index in 0..archive.len() {
            let mut entry = archive.by_index(index).unwrap();
            if !entry.name().ends_with(".xml") {
                continue;
            }
            let mut data = Vec::new();
            std::io::Read::read_to_end(&mut entry, &mut data).unwrap();
            inputs.push(data);
            parts += 1;
        }
    }
    // The benchmark fixtures are generated and gitignored, so a fresh
    // checkout has only the parts of the tracked unencrypted package.
    assert!(parts >= 8, "only {parts} fixture parts");
    let corpus = root.join("security/fuzz-corpus");
    let mut seeds = 0usize;
    for directory in std::fs::read_dir(&corpus).unwrap() {
        let directory = directory.unwrap().path();
        if !directory.is_dir() {
            continue;
        }
        for entry in std::fs::read_dir(&directory).unwrap() {
            inputs.push(std::fs::read(entry.unwrap().path()).unwrap());
            seeds += 1;
        }
    }
    assert!(seeds >= 20, "only {seeds} corpus seeds");

    // Each marker, whole or cut short, at every offset across several
    // blocks, after filler that holds decoy `:` and `!` bytes.
    let filler = b"<si><t>a:b!c<!x:spac</t></si>";
    for marker in [
        b":space".as_slice(),
        b"<![CDATA[",
        b":spac",
        b"<![CDATA",
        b"![CDATA[",
    ] {
        for offset in 0..200usize {
            let mut bytes: Vec<u8> = filler.iter().copied().cycle().take(offset).collect();
            bytes.extend_from_slice(marker);
            inputs.push(bytes.clone());
            bytes.extend(filler.iter().copied().cycle().take(offset % 70));
            inputs.push(bytes);
        }
    }
    let alphabet = b":!<[spaceCDATx ";
    let mut state = 0x5CA4_0000_0000_0001_u64;
    for _ in 0..50_000 {
        state ^= state << 13;
        state ^= state >> 7;
        state ^= state << 17;
        let len = usize::try_from(state % 300).unwrap();
        let bytes = (0..len)
            .map(|_| {
                state ^= state << 13;
                state ^= state >> 7;
                state ^= state << 17;
                alphabet[usize::try_from(state % alphabet.len() as u64).unwrap()]
            })
            .collect();
        inputs.push(bytes);
    }

    let mut positive = 0usize;
    for bytes in &inputs {
        let expected = previous_shared_strings_need_raw_scan(bytes);
        assert_eq!(
            shared_strings_need_raw_scan(bytes),
            expected,
            "{:?}",
            String::from_utf8_lossy(&bytes[..bytes.len().min(256)])
        );
        positive += usize::from(expected);
    }
    // Every whole marker placed above is found; most random inputs are not.
    assert!(positive >= 800 && inputs.len() - positive >= 40_000);
    println!(
        "compared {} inputs ({parts} fixture parts, {seeds} corpus seeds), {positive} positive",
        inputs.len()
    );
}

#[test]
fn scan_shared_string_text_reads_from_buffered_stream() {
    struct ChunkedReader {
        bytes: Vec<u8>,
        offset: usize,
    }

    impl std::io::Read for ChunkedReader {
        fn read(&mut self, buf: &mut [u8]) -> std::io::Result<usize> {
            if self.offset == self.bytes.len() {
                return Ok(0);
            }
            let len = (self.bytes.len() - self.offset).min(buf.len()).min(3);
            buf[..len].copy_from_slice(&self.bytes[self.offset..self.offset + len]);
            self.offset += len;
            Ok(len)
        }
    }

    let reader = std::io::BufReader::with_capacity(
        5,
        ChunkedReader {
            bytes: b"<sst><si><t>  spaced  </t></si></sst>".to_vec(),
            offset: 0,
        },
    );
    let items = scan_shared_string_text(reader).unwrap();
    assert_eq!(items[0].plain.as_deref(), Some("  spaced  "));
}

#[test]
fn read_shared_strings_part_preserves_highly_compressible_whitespace() {
    use std::io::Write;

    let padding = " ".repeat(1024 * 1024);
    let xml = format!(
        "<sst xmlns=\"{}\"><si><t xml:space=\"preserve\">{padding}value{padding}</t></si></sst>",
        sheetkit_xml::namespaces::SPREADSHEET_ML
    );
    let mut zip_bytes = Vec::new();
    {
        let mut writer = zip::ZipWriter::new(std::io::Cursor::new(&mut zip_bytes));
        writer
            .start_file(
                "xl/sharedStrings.xml",
                SimpleFileOptions::default().compression_method(CompressionMethod::Deflated),
            )
            .unwrap();
        writer.write_all(xml.as_bytes()).unwrap();
        writer.finish().unwrap();
    }
    assert!(zip_bytes.len() < xml.len() / 100);

    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(zip_bytes)).unwrap();
    let sst = read_shared_strings_part(&mut archive, "xl/sharedStrings.xml")
        .unwrap()
        .unwrap();
    assert_eq!(
        sst.items[0].t.as_ref().unwrap().value,
        format!("{padding}value{padding}")
    );
}

#[test]
fn read_shared_strings_part_opens_and_reads_entry_once() {
    struct CountingEntry<'archive> {
        reader: std::io::Cursor<&'archive [u8]>,
        actual_bytes: &'archive mut usize,
    }

    impl std::io::Read for CountingEntry<'_> {
        fn read(&mut self, buffer: &mut [u8]) -> std::io::Result<usize> {
            let count = self.reader.read(buffer)?;
            *self.actual_bytes += count;
            Ok(count)
        }
    }

    struct CountingArchive {
        bytes: Vec<u8>,
        opens: usize,
        actual_bytes: usize,
    }

    impl ArchiveAccess for CountingArchive {
        type Entry<'entry>
            = CountingEntry<'entry>
        where
            Self: 'entry;

        fn entry_names(&self) -> Vec<String> {
            vec!["xl/sharedStrings.xml".to_string()]
        }

        fn entry<'entry>(&'entry mut self, name: &str, _xml: bool) -> Result<Self::Entry<'entry>> {
            assert_eq!(name, "xl/sharedStrings.xml");
            self.opens += 1;
            Ok(CountingEntry {
                reader: std::io::Cursor::new(&self.bytes),
                actual_bytes: &mut self.actual_bytes,
            })
        }

        fn entry_optional<'entry>(
            &'entry mut self,
            name: &str,
            xml: bool,
        ) -> Result<Option<Self::Entry<'entry>>> {
            self.entry(name, xml).map(Some)
        }

        fn pending_error(&mut self) -> Option<Error> {
            None
        }

        fn charge_retained(&mut self, _amount: u64) -> Result<()> {
            Ok(())
        }
    }

    let bytes = format!(
        "<sst xmlns=\"{}\"><si><t xml:space=\"preserve\"> value </t></si></sst>",
        sheetkit_xml::namespaces::SPREADSHEET_ML
    )
    .into_bytes();
    let mut archive = CountingArchive {
        bytes,
        opens: 0,
        actual_bytes: 0,
    };

    let sst = read_shared_strings_part(&mut archive, "xl/sharedStrings.xml")
        .unwrap()
        .unwrap();

    assert_eq!(archive.opens, 1);
    assert_eq!(archive.actual_bytes, archive.bytes.len());
    assert_eq!(sst.items[0].t.as_ref().unwrap().value, " value ");
}

#[test]
fn clean_control_metadata_round_trips_without_rebuild() {
    let mut workbook = Workbook::new();
    workbook
        .add_form_control(
            "Sheet1",
            crate::control::FormControlConfig::button("B2", "Run"),
        )
        .unwrap();
    let first = workbook.save_to_buffer().unwrap();
    let options = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let reopened = Workbook::open_from_buffer_with_options(&first, &options).unwrap();

    assert!(!reopened.sheet_controls_dirty[0]);
    let second = reopened.save_to_buffer().unwrap();

    let first_sheet = String::from_utf8(zip_part(&first, "xl/worksheets/sheet1.xml")).unwrap();
    let second_sheet = String::from_utf8(zip_part(&second, "xl/worksheets/sheet1.xml")).unwrap();
    assert_eq!(
        parse_worksheet_control_entries(&second_sheet).unwrap(),
        parse_worksheet_control_entries(&first_sheet).unwrap()
    );
    assert!(second_sheet.contains("<legacyDrawing r:id=\"rId2\"/>"));
}

#[test]
fn test_shared_string_whitespace_survives_open_save_reopen() {
    let mut workbook = Workbook::new();
    workbook
        .set_cell_value("Sheet1", "A1", CellValue::String("placeholder".to_string()))
        .unwrap();
    let base = workbook.save_to_buffer().unwrap();
    let exact = "  leading\tand\nmultiple  spaces & entities <ok>  rich tail  ";
    let sst = format!(
        "{XML_DECLARATION}\n<sst xmlns=\"{}\" count=\"1\" uniqueCount=\"1\"><si><t xml:space=\"preserve\">  leading&#9;and&#10;multiple  spaces &amp; entities &lt;ok&gt;  </t><r><rPr><b/></rPr><t xml:space=\"preserve\">rich </t></r><r><t><![CDATA[tail  ]]></t></r></si></sst>",
        sheetkit_xml::namespaces::SPREADSHEET_ML
    );
    let input = rewrite_zip_parts(&base, &[("xl/sharedStrings.xml", Some(sst.into_bytes()))]);
    let opened = Workbook::open_from_buffer(&input).unwrap();
    assert_eq!(
        opened.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String(exact.to_string())
    );
    let saved = opened.save_to_buffer().unwrap();
    let reopened = Workbook::open_from_buffer(&saved).unwrap();
    assert_eq!(
        reopened.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String(exact.to_string())
    );
    let roundtripped = reopened.sst_runtime.to_sst();
    let item = &roundtripped.items[0];
    assert_eq!(
        item.t.as_ref().unwrap().value,
        "  leading\tand\nmultiple  spaces & entities <ok>  "
    );
    assert_eq!(item.r[0].t.value, "rich ");
    assert!(item.r[0].r_pr.as_ref().unwrap().b.is_some());
    assert_eq!(item.r[1].t.value, "tail  ");
}

fn workbook_with_slicer() -> Workbook {
    let mut workbook = Workbook::new();
    workbook
        .add_table(
            "Sheet1",
            &crate::table::TableConfig {
                name: "Table1".to_string(),
                display_name: "Table1".to_string(),
                range: "A1:B3".to_string(),
                columns: vec![
                    crate::table::TableColumn {
                        name: "Status".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                    crate::table::TableColumn {
                        name: "Value".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                ],
                ..crate::table::TableConfig::default()
            },
        )
        .unwrap();
    workbook
        .add_slicer(
            "Sheet1",
            &crate::slicer::SlicerConfig {
                name: "StatusFilter".to_string(),
                cell: "D1".to_string(),
                table_name: "Table1".to_string(),
                column_name: "Status".to_string(),
                caption: None,
                style: None,
                width: None,
                height: None,
                show_caption: None,
                column_count: None,
            },
        )
        .unwrap();
    workbook
}

#[test]
fn test_eager_slicer_parts_are_emitted_once_across_two_saves() {
    use crate::workbook::open_options::{AuxParts, OpenOptions, ReadMode};

    let initial = workbook_with_slicer().save_to_buffer().unwrap();
    let options = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let opened = Workbook::open_from_buffer_with_options(&initial, &options).unwrap();
    let first = opened.save_to_buffer().unwrap();
    let reopened = Workbook::open_from_buffer_with_options(&first, &options).unwrap();
    let second = reopened.save_to_buffer().unwrap();

    for buffer in [&first, &second] {
        assert_eq!(zip_entry_count(buffer, "xl/slicers/slicer1.xml"), 1);
        assert_eq!(
            zip_entry_count(buffer, "xl/slicerCaches/slicerCache1.xml"),
            1
        );
    }
}

#[test]
fn test_lazy_hydration_preserves_malformed_slicer_parts_as_raw() {
    use crate::workbook::open_options::{AuxParts, OpenOptions, ReadMode};

    let initial = workbook_with_slicer().save_to_buffer().unwrap();
    let malformed_slicer = b"<x14:slicers><broken>".to_vec();
    let malformed_cache = b"<x14:slicerCacheDefinition><broken>".to_vec();
    let input = rewrite_zip_parts(
        &initial,
        &[
            ("xl/slicers/slicer1.xml", Some(malformed_slicer.clone())),
            (
                "xl/slicerCaches/slicerCache1.xml",
                Some(malformed_cache.clone()),
            ),
        ],
    );
    let options = OpenOptions::new()
        .read_mode(ReadMode::Lazy)
        .aux_parts(AuxParts::Deferred);
    let mut opened = Workbook::open_from_buffer_with_options(&input, &options).unwrap();
    assert!(opened.delete_slicer("Sheet1", "Missing").is_err());
    let saved = opened.save_to_buffer().unwrap();

    assert_eq!(zip_entry_count(&saved, "xl/slicers/slicer1.xml"), 1);
    assert_eq!(zip_part(&saved, "xl/slicers/slicer1.xml"), malformed_slicer);
    assert_eq!(
        zip_entry_count(&saved, "xl/slicerCaches/slicerCache1.xml"),
        1
    );
    assert_eq!(
        zip_part(&saved, "xl/slicerCaches/slicerCache1.xml"),
        malformed_cache
    );
}

#[test]
fn test_open_from_buffer_invalid_data() {
    let result = Workbook::open_from_buffer(b"not a zip file");
    assert!(result.is_err());
}

#[cfg(feature = "encryption")]
#[test]
fn test_save_and_open_with_password_roundtrip() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("encrypted.xlsx");

    // Create a workbook with some data
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("Hello".to_string()))
        .unwrap();
    wb.set_cell_value("Sheet1", "B2", CellValue::Number(42.0))
        .unwrap();

    // Save with password
    wb.save_with_password(&path, "test123").unwrap();

    // Verify it's a CFB file, not a ZIP
    let data = std::fs::read(&path).unwrap();
    assert_eq!(
        &data[..8],
        &[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]
    );

    // Open without password should fail
    let result = Workbook::open(&path);
    assert!(matches!(result, Err(Error::FileEncrypted)));

    // Open with wrong password should fail
    let result = Workbook::open_with_password(&path, "wrong");
    assert!(matches!(result, Err(Error::IncorrectPassword)));

    // Open with correct password should succeed
    let wb2 = Workbook::open_with_password(&path, "test123").unwrap();
    assert_eq!(
        wb2.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("Hello".to_string())
    );
    assert_eq!(
        wb2.get_cell_value("Sheet1", "B2").unwrap(),
        CellValue::Number(42.0)
    );
}

/// Create a test xlsx buffer with extra custom ZIP entries that sheetkit
/// does not natively handle.
fn create_xlsx_with_custom_entries() -> Vec<u8> {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("hello".to_string()))
        .unwrap();
    let base_buf = wb.save_to_buffer().unwrap();

    // Re-open the ZIP and inject custom entries.
    let cursor = std::io::Cursor::new(&base_buf);
    let mut archive = zip::ZipArchive::new(cursor).unwrap();
    let mut out = Vec::new();
    {
        let out_cursor = std::io::Cursor::new(&mut out);
        let mut zip_writer = zip::ZipWriter::new(out_cursor);
        let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);

        // Copy all existing entries.
        for i in 0..archive.len() {
            let mut entry = archive.by_index(i).unwrap();
            let name = entry.name().to_string();
            let mut data = Vec::new();
            std::io::Read::read_to_end(&mut entry, &mut data).unwrap();
            zip_writer.start_file(&name, options).unwrap();
            std::io::Write::write_all(&mut zip_writer, &data).unwrap();
        }

        // Add custom entries that sheetkit does not handle.
        zip_writer
            .start_file("customXml/item1.xml", options)
            .unwrap();
        std::io::Write::write_all(&mut zip_writer, b"<custom>data1</custom>").unwrap();

        zip_writer
            .start_file("customXml/itemProps1.xml", options)
            .unwrap();
        std::io::Write::write_all(
            &mut zip_writer,
            b"<ds:datastoreItem xmlns:ds=\"http://schemas.openxmlformats.org/officeDocument/2006/customXml\"/>",
        )
        .unwrap();

        zip_writer
            .start_file("xl/printerSettings/printerSettings1.bin", options)
            .unwrap();
        std::io::Write::write_all(&mut zip_writer, b"\x00\x01\x02\x03PRINTER").unwrap();

        zip_writer.finish().unwrap();
    }
    out
}

#[test]
fn test_unknown_zip_entries_preserved_on_roundtrip() {
    let buf = create_xlsx_with_custom_entries();

    // Open, verify the data is still accessible.
    let wb = Workbook::open_from_buffer(&buf).unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("hello".to_string())
    );

    // Save and re-open.
    let saved = wb.save_to_buffer().unwrap();
    let cursor = std::io::Cursor::new(&saved);
    let mut archive = zip::ZipArchive::new(cursor).unwrap();

    // Verify custom entries are present in the output.
    let mut custom_xml = String::new();
    std::io::Read::read_to_string(
        &mut archive.by_name("customXml/item1.xml").unwrap(),
        &mut custom_xml,
    )
    .unwrap();
    assert_eq!(custom_xml, "<custom>data1</custom>");

    let mut props_xml = String::new();
    std::io::Read::read_to_string(
        &mut archive.by_name("customXml/itemProps1.xml").unwrap(),
        &mut props_xml,
    )
    .unwrap();
    assert!(props_xml.contains("datastoreItem"));

    let mut printer = Vec::new();
    std::io::Read::read_to_end(
        &mut archive
            .by_name("xl/printerSettings/printerSettings1.bin")
            .unwrap(),
        &mut printer,
    )
    .unwrap();
    assert_eq!(printer, b"\x00\x01\x02\x03PRINTER");
}

#[test]
fn test_unknown_entries_survive_multiple_roundtrips() {
    let buf = create_xlsx_with_custom_entries();
    let wb1 = Workbook::open_from_buffer(&buf).unwrap();
    let buf2 = wb1.save_to_buffer().unwrap();
    let wb2 = Workbook::open_from_buffer(&buf2).unwrap();
    let buf3 = wb2.save_to_buffer().unwrap();

    let cursor = std::io::Cursor::new(&buf3);
    let mut archive = zip::ZipArchive::new(cursor).unwrap();

    let mut custom_xml = String::new();
    std::io::Read::read_to_string(
        &mut archive.by_name("customXml/item1.xml").unwrap(),
        &mut custom_xml,
    )
    .unwrap();
    assert_eq!(custom_xml, "<custom>data1</custom>");

    let mut printer = Vec::new();
    std::io::Read::read_to_end(
        &mut archive
            .by_name("xl/printerSettings/printerSettings1.bin")
            .unwrap(),
        &mut printer,
    )
    .unwrap();
    assert_eq!(printer, b"\x00\x01\x02\x03PRINTER");
}

#[test]
fn test_new_workbook_has_no_unknown_parts() {
    let wb = Workbook::new();
    let buf = wb.save_to_buffer().unwrap();
    let wb2 = Workbook::open_from_buffer(&buf).unwrap();
    assert!(wb2.unknown_parts.is_empty());
}

#[test]
fn test_known_entries_not_duplicated_as_unknown() {
    let wb = Workbook::new();
    let buf = wb.save_to_buffer().unwrap();
    let wb2 = Workbook::open_from_buffer(&buf).unwrap();

    // None of the standard entries should appear in unknown_parts.
    let unknown_paths: Vec<&str> = wb2.unknown_parts.iter().map(|(p, _)| p.as_str()).collect();
    assert!(
        !unknown_paths.contains(&"[Content_Types].xml"),
        "Content_Types should not be in unknown_parts"
    );
    assert!(
        !unknown_paths.contains(&"xl/workbook.xml"),
        "workbook.xml should not be in unknown_parts"
    );
    assert!(
        !unknown_paths.contains(&"xl/styles.xml"),
        "styles.xml should not be in unknown_parts"
    );
}

#[test]
fn test_modifications_preserved_alongside_unknown_parts() {
    let buf = create_xlsx_with_custom_entries();
    let mut wb = Workbook::open_from_buffer(&buf).unwrap();

    // Modify data in the workbook.
    wb.set_cell_value("Sheet1", "B1", CellValue::Number(42.0))
        .unwrap();

    let saved = wb.save_to_buffer().unwrap();
    let wb2 = Workbook::open_from_buffer(&saved).unwrap();

    // Original data preserved.
    assert_eq!(
        wb2.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("hello".to_string())
    );
    // New data present.
    assert_eq!(
        wb2.get_cell_value("Sheet1", "B1").unwrap(),
        CellValue::Number(42.0)
    );
    // Unknown parts still present.
    let cursor = std::io::Cursor::new(&saved);
    let mut archive = zip::ZipArchive::new(cursor).unwrap();
    assert!(archive.by_name("customXml/item1.xml").is_ok());
}

#[test]
fn test_threaded_comment_person_rel_in_workbook_rels() {
    let mut wb = Workbook::new();
    wb.add_threaded_comment(
        "Sheet1",
        "A1",
        &crate::threaded_comment::ThreadedCommentInput {
            author: "Alice".to_string(),
            text: "Test comment".to_string(),
            parent_id: None,
        },
    )
    .unwrap();

    let buf = wb.save_to_buffer().unwrap();
    let wb2 = Workbook::open_from_buffer(&buf).unwrap();

    // Verify workbook_rels contains a REL_TYPE_PERSON relationship.
    let has_person_rel = wb2.workbook_rels.relationships.iter().any(|r| {
        r.rel_type == sheetkit_xml::threaded_comment::REL_TYPE_PERSON
            && r.target == "persons/person.xml"
    });
    assert!(
        has_person_rel,
        "workbook_rels must contain a person relationship for threaded comments"
    );
}

#[test]
fn test_no_person_rel_without_threaded_comments() {
    let wb = Workbook::new();
    let buf = wb.save_to_buffer().unwrap();
    let wb2 = Workbook::open_from_buffer(&buf).unwrap();

    let has_person_rel = wb2
        .workbook_rels
        .relationships
        .iter()
        .any(|r| r.rel_type == sheetkit_xml::threaded_comment::REL_TYPE_PERSON);
    assert!(
        !has_person_rel,
        "workbook_rels must not contain a person relationship when there are no threaded comments"
    );
}

#[cfg(feature = "encryption")]
#[test]
fn test_open_encrypted_file_without_password_returns_file_encrypted() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("encrypted2.xlsx");

    let wb = Workbook::new();
    wb.save_with_password(&path, "secret").unwrap();

    let result = Workbook::open(&path);
    assert!(matches!(result, Err(Error::FileEncrypted)))
}

#[test]
fn test_workbook_format_from_content_type() {
    use sheetkit_xml::content_types::mime_types;
    assert_eq!(
        WorkbookFormat::from_content_type(mime_types::WORKBOOK),
        Some(WorkbookFormat::Xlsx)
    );
    assert_eq!(
        WorkbookFormat::from_content_type(mime_types::WORKBOOK_MACRO),
        Some(WorkbookFormat::Xlsm)
    );
    assert_eq!(
        WorkbookFormat::from_content_type(mime_types::WORKBOOK_TEMPLATE),
        Some(WorkbookFormat::Xltx)
    );
    assert_eq!(
        WorkbookFormat::from_content_type(mime_types::WORKBOOK_TEMPLATE_MACRO),
        Some(WorkbookFormat::Xltm)
    );
    assert_eq!(
        WorkbookFormat::from_content_type(mime_types::WORKBOOK_ADDIN_MACRO),
        Some(WorkbookFormat::Xlam)
    );
    assert_eq!(
        WorkbookFormat::from_content_type("application/unknown"),
        None
    );
}

#[test]
fn test_workbook_format_content_type_roundtrip() {
    for fmt in [
        WorkbookFormat::Xlsx,
        WorkbookFormat::Xlsm,
        WorkbookFormat::Xltx,
        WorkbookFormat::Xltm,
        WorkbookFormat::Xlam,
    ] {
        let ct = fmt.content_type();
        assert_eq!(WorkbookFormat::from_content_type(ct), Some(fmt));
    }
}

#[test]
fn test_new_workbook_defaults_to_xlsx_format() {
    let wb = Workbook::new();
    assert_eq!(wb.format(), WorkbookFormat::Xlsx);
}

#[test]
fn test_xlsx_roundtrip_preserves_format() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("roundtrip_format.xlsx");

    let wb = Workbook::new();
    assert_eq!(wb.format(), WorkbookFormat::Xlsx);
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(wb2.format(), WorkbookFormat::Xlsx);
}

#[test]
fn test_save_writes_correct_content_type_for_each_extension() {
    let dir = TempDir::new().unwrap();

    let cases = [
        (WorkbookFormat::Xlsx, "test.xlsx"),
        (WorkbookFormat::Xlsm, "test.xlsm"),
        (WorkbookFormat::Xltx, "test.xltx"),
        (WorkbookFormat::Xltm, "test.xltm"),
        (WorkbookFormat::Xlam, "test.xlam"),
    ];

    for (expected_fmt, filename) in cases {
        let path = dir.path().join(filename);
        let wb = Workbook::new();
        wb.save(&path).unwrap();

        let file = std::fs::File::open(&path).unwrap();
        let mut archive = zip::ZipArchive::new(file).unwrap();

        let ct: ContentTypes = read_xml_part(&mut archive, "[Content_Types].xml").unwrap();
        let wb_override = ct
            .overrides
            .iter()
            .find(|o| o.part_name == "/xl/workbook.xml")
            .expect("workbook override must exist");
        assert_eq!(
            wb_override.content_type,
            expected_fmt.content_type(),
            "content type mismatch for {}",
            filename
        );
    }
}

#[test]
fn test_set_format_changes_workbook_format() {
    let mut wb = Workbook::new();
    assert_eq!(wb.format(), WorkbookFormat::Xlsx);

    wb.set_format(WorkbookFormat::Xlsm);
    assert_eq!(wb.format(), WorkbookFormat::Xlsm);
}

#[test]
fn test_save_buffer_roundtrip_with_xlsm_format() {
    let mut wb = Workbook::new();
    wb.set_format(WorkbookFormat::Xlsm);
    wb.set_cell_value("Sheet1", "A1", CellValue::String("test".to_string()))
        .unwrap();

    let buf = wb.save_to_buffer().unwrap();
    let wb2 = Workbook::open_from_buffer(&buf).unwrap();
    assert_eq!(wb2.format(), WorkbookFormat::Xlsm);
    assert_eq!(
        wb2.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("test".to_string())
    );
}

#[test]
fn test_open_with_default_options_is_equivalent_to_open() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("default_opts.xlsx");
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("test".to_string()))
        .unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open_with_options(&path, &OpenOptions::default()).unwrap();
    assert_eq!(wb2.sheet_names(), vec!["Sheet1"]);
    assert_eq!(
        wb2.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("test".to_string())
    );
}

#[test]
fn test_format_inference_from_content_types_overrides() {
    use sheetkit_xml::content_types::mime_types;

    // Simulate a content_types with xlsm workbook type.
    let ct = ContentTypes {
        xmlns: "http://schemas.openxmlformats.org/package/2006/content-types".to_string(),
        defaults: vec![],
        overrides: vec![ContentTypeOverride {
            part_name: "/xl/workbook.xml".to_string(),
            content_type: mime_types::WORKBOOK_MACRO.to_string(),
        }],
    };

    let detected = ct
        .overrides
        .iter()
        .find(|o| o.part_name == "/xl/workbook.xml")
        .and_then(|o| WorkbookFormat::from_content_type(&o.content_type))
        .unwrap_or_default();
    assert_eq!(detected, WorkbookFormat::Xlsm);
}

#[test]
fn test_workbook_format_default_is_xlsx() {
    assert_eq!(WorkbookFormat::default(), WorkbookFormat::Xlsx);
}

fn build_xlsm_with_vba(vba_bytes: &[u8]) -> Vec<u8> {
    use std::io::Write;
    let mut buf = Vec::new();
    {
        let cursor = std::io::Cursor::new(&mut buf);
        let mut zip = zip::ZipWriter::new(cursor);
        let opts = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);

        let ct_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>
  <Override PartName="/xl/workbook.xml" ContentType="{wb_ct}"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="{ws_ct}"/>
  <Override PartName="/xl/styles.xml" ContentType="{st_ct}"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="{sst_ct}"/>
  <Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>
</Types>"#,
            wb_ct = mime_types::WORKBOOK_MACRO,
            ws_ct = mime_types::WORKSHEET,
            st_ct = mime_types::STYLES,
            sst_ct = mime_types::SHARED_STRINGS,
        );
        zip.start_file("[Content_Types].xml", opts).unwrap();
        zip.write_all(ct_xml.as_bytes()).unwrap();

        let pkg_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
        zip.start_file("_rels/.rels", opts).unwrap();
        zip.write_all(pkg_rels.as_bytes()).unwrap();

        let wb_rels = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="{ws_rel}" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="{st_rel}" Target="styles.xml"/>
  <Relationship Id="rId3" Type="{sst_rel}" Target="sharedStrings.xml"/>
  <Relationship Id="rId4" Type="{vba_rel}" Target="vbaProject.bin"/>
</Relationships>"#,
            ws_rel = rel_types::WORKSHEET,
            st_rel = rel_types::STYLES,
            sst_rel = rel_types::SHARED_STRINGS,
            vba_rel = VBA_PROJECT_REL_TYPE,
        );
        zip.start_file("xl/_rels/workbook.xml.rels", opts).unwrap();
        zip.write_all(wb_rels.as_bytes()).unwrap();

        let wb_xml = concat!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main""#,
            r#" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#,
            r#"<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>"#,
            r#"</workbook>"#,
        );
        zip.start_file("xl/workbook.xml", opts).unwrap();
        zip.write_all(wb_xml.as_bytes()).unwrap();

        let ws_xml = concat!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main""#,
            r#" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#,
            r#"<sheetData/>"#,
            r#"</worksheet>"#,
        );
        zip.start_file("xl/worksheets/sheet1.xml", opts).unwrap();
        zip.write_all(ws_xml.as_bytes()).unwrap();

        let styles_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>"#;
        zip.start_file("xl/styles.xml", opts).unwrap();
        zip.write_all(styles_xml.as_bytes()).unwrap();

        let sst_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="0" uniqueCount="0"/>"#;
        zip.start_file("xl/sharedStrings.xml", opts).unwrap();
        zip.write_all(sst_xml.as_bytes()).unwrap();

        zip.start_file("xl/vbaProject.bin", opts).unwrap();
        zip.write_all(vba_bytes).unwrap();

        zip.finish().unwrap();
    }
    buf
}

#[test]
fn test_vba_blob_loaded_when_present() {
    use crate::workbook::open_options::{AuxParts, OpenOptions, ReadMode};

    let vba_data = b"FAKE_VBA_PROJECT_BINARY_DATA_1234567890";
    let xlsm = build_xlsm_with_vba(vba_data);
    let opts = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let wb = Workbook::open_from_buffer_with_options(&xlsm, &opts).unwrap();
    assert!(wb.vba_blob.is_some());
    assert_eq!(wb.vba_blob.as_deref().unwrap(), vba_data);
}

#[test]
fn lazy_vba_open_applies_exact_and_plus_one_input_limits() {
    let vba_data = b"FINITE_VBA_PROJECT";
    let xlsm = build_xlsm_with_vba(vba_data);
    let exact = crate::vba::VbaLimits {
        input_bytes: vba_data.len() as u64,
        ..crate::vba::VbaLimits::default()
    };
    let workbook =
        Workbook::open_from_buffer_with_options(&xlsm, &OpenOptions::new().vba_limits(exact))
            .unwrap();
    assert_eq!(workbook.get_vba_project(), Some(vba_data.as_slice()));

    let rejected = crate::vba::VbaLimits {
        input_bytes: vba_data.len() as u64 - 1,
        ..crate::vba::VbaLimits::default()
    };
    let error = match Workbook::open_from_buffer_with_options(
        &xlsm,
        &OpenOptions::new().vba_limits(rejected),
    ) {
        Ok(_) => panic!("expected VBA input limit"),
        Err(error) => error,
    };
    assert_eq!(
        error.resource_metadata().unwrap().dimension(),
        crate::resource::ResourceDimension::InputBytes
    );
}

#[test]
fn macro_free_target_strips_vba_without_mutating_source() {
    let vba_data = b"VALIDATED_VBA_PROJECT";
    let source = build_xlsm_with_vba(vba_data);
    let workbook = Workbook::open_from_buffer(&source).unwrap();
    let directory = TempDir::new().unwrap();
    let xlsx_path = directory.path().join("converted.xlsx");
    let xlsm_path = directory.path().join("preserved.xlsm");

    workbook.save(&xlsx_path).unwrap();
    let mut xlsx = zip::ZipArchive::new(std::fs::File::open(&xlsx_path).unwrap()).unwrap();
    assert!(xlsx.by_name("xl/vbaProject.bin").is_err());
    let content_types: ContentTypes = read_xml_part(&mut xlsx, "[Content_Types].xml").unwrap();
    assert!(content_types
        .overrides
        .iter()
        .all(|entry| entry.content_type != VBA_PROJECT_CONTENT_TYPE));
    let relationships: Relationships =
        read_xml_part(&mut xlsx, "xl/_rels/workbook.xml.rels").unwrap();
    assert!(relationships
        .relationships
        .iter()
        .all(|entry| entry.rel_type != VBA_PROJECT_REL_TYPE));
    drop(xlsx);

    workbook.save(&xlsm_path).unwrap();
    let mut xlsm = zip::ZipArchive::new(std::fs::File::open(&xlsm_path).unwrap()).unwrap();
    let mut preserved = Vec::new();
    xlsm.by_name("xl/vbaProject.bin")
        .unwrap()
        .read_to_end(&mut preserved)
        .unwrap();
    assert_eq!(preserved, vba_data);
}

#[cfg(feature = "encryption")]
#[test]
fn encrypted_save_infers_target_format_for_vba_filtering() {
    let password = "bounded-password";
    let vba_data = b"ENCRYPTED_VBA_PROJECT";
    let workbook = Workbook::open_from_buffer(&build_xlsm_with_vba(vba_data)).unwrap();
    let directory = TempDir::new().unwrap();

    for (extension, preserves_vba) in [("xlsx", false), ("xlsm", true)] {
        let path = directory.path().join(format!("encrypted.{extension}"));
        workbook.save_with_password(&path, password).unwrap();
        let encrypted = std::fs::read(path).unwrap();
        let decrypted = crate::crypt::decrypt_xlsx(&encrypted, password).unwrap();
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(decrypted)).unwrap();
        assert_eq!(archive.by_name("xl/vbaProject.bin").is_ok(), preserves_vba);
    }
}

#[cfg(feature = "encryption")]
#[test]
fn encrypted_save_limits_accept_exact_package_and_reject_plus_one() {
    let workbook = Workbook::new();
    let directory = TempDir::new().unwrap();
    let baseline_path = directory.path().join("baseline.xlsx");
    let exact_path = directory.path().join("exact.xlsx");
    let rejected_path = directory.path().join("rejected.xlsx");
    workbook
        .save_with_password(&baseline_path, "password")
        .unwrap();
    let baseline = std::fs::read(&baseline_path).unwrap();
    let compound = cfb::CompoundFile::open(std::io::Cursor::new(baseline)).unwrap();
    let package_limit = compound.entry("/EncryptedPackage").unwrap().len();

    workbook
        .save_with_password_with_limits(
            &exact_path,
            "password",
            crate::crypt::CryptLimits {
                encrypted_package_bytes: package_limit,
                ..crate::crypt::CryptLimits::default()
            },
        )
        .unwrap();
    let error = workbook
        .save_with_password_with_limits(
            &rejected_path,
            "password",
            crate::crypt::CryptLimits {
                encrypted_package_bytes: package_limit - 1,
                ..crate::crypt::CryptLimits::default()
            },
        )
        .unwrap_err();
    let metadata = error.resource_metadata().expect("resource metadata");
    assert_eq!(metadata.operation(), crate::ResourceOperation::Encrypt);
    assert_eq!(metadata.dimension(), crate::ResourceDimension::InputBytes);
    assert_eq!(metadata.limit(), package_limit - 1);
    assert_eq!(metadata.observed(), package_limit);
    assert!(!rejected_path.exists());
}

#[test]
fn failed_atomic_xlsx_stage_preserves_destination_and_workbook() {
    let vba_data = b"REUSABLE_VBA_PROJECT";
    let workbook = Workbook::open_from_buffer(&build_xlsm_with_vba(vba_data)).unwrap();
    let directory = TempDir::new().unwrap();
    let destination = directory.path().join("existing.xlsx");
    let later = directory.path().join("later.xlsm");
    let original = b"existing destination bytes";
    std::fs::write(&destination, original).unwrap();

    let error = atomic_write_file(
        &destination,
        crate::save::SaveOptions::default(),
        crate::save::SaveSymlinkPolicy::Follow,
        |file| {
            let mut zip = zip::ZipWriter::new(file);
            let options =
                SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
            workbook.write_zip_contents(
                &mut zip,
                options,
                Some(WorkbookFormat::Xlsx),
                crate::save::SaveLimits::default(),
            )?;
            zip.finish()
                .map_err(|error| Error::Zip(error.to_string()))?;
            Err(Error::Internal(
                "injected before atomic replace".to_string(),
            ))
        },
    )
    .unwrap_err();
    assert!(matches!(error, Error::Internal(_)));
    assert_eq!(std::fs::read(&destination).unwrap(), original);
    assert_eq!(std::fs::read_dir(directory.path()).unwrap().count(), 1);

    workbook.save(&later).unwrap();
    let mut archive = zip::ZipArchive::new(std::fs::File::open(later).unwrap()).unwrap();
    let mut preserved = Vec::new();
    archive
        .by_name("xl/vbaProject.bin")
        .unwrap()
        .read_to_end(&mut preserved)
        .unwrap();
    assert_eq!(preserved, vba_data);
}

const DURABLE: crate::save::SaveOptions = crate::save::SaveOptions { durable: true };

fn sheetkit_temporaries(directory: &Path) -> Vec<String> {
    std::fs::read_dir(directory)
        .unwrap()
        .map(|entry| entry.unwrap().file_name().to_string_lossy().into_owned())
        .filter(|name| name.starts_with(".sheetkit-"))
        .collect()
}

fn take_sync_calls() -> Vec<&'static str> {
    SYNC_CALLS.with(|calls| std::mem::take(&mut *calls.borrow_mut()))
}

fn expected_durable_syncs() -> Vec<&'static str> {
    if cfg!(unix) {
        vec!["file", "dir"]
    } else {
        vec!["file"]
    }
}

#[test]
fn default_save_requests_neither_file_nor_directory_sync() {
    let directory = TempDir::new().unwrap();
    let destination = directory.path().join("existing.xlsx");
    std::fs::write(&destination, b"old contents").unwrap();

    atomic_write_file_with_sync(
        &destination,
        crate::save::SaveOptions::default(),
        crate::save::SaveSymlinkPolicy::Follow,
        |file| {
            file.write_all(b"new contents")?;
            Ok(())
        },
        |_| panic!("default save must not sync the file"),
        |_| panic!("default save must not sync the directory"),
    )
    .unwrap();

    assert_eq!(std::fs::read(&destination).unwrap(), b"new contents");
    assert!(sheetkit_temporaries(directory.path()).is_empty());
}

#[test]
fn durable_save_syncs_file_before_rename_and_directory_after() {
    let directory = TempDir::new().unwrap();
    let destination = directory.path().join("existing.xlsx");
    std::fs::write(&destination, b"old contents").unwrap();
    let events = std::cell::RefCell::new(Vec::new());

    atomic_write_file_with_sync(
        &destination,
        DURABLE,
        crate::save::SaveSymlinkPolicy::Follow,
        |file| {
            file.write_all(b"new contents")?;
            Ok(())
        },
        |_| {
            let current = std::fs::read(&destination).unwrap();
            events.borrow_mut().push(("file", current));
            Ok(())
        },
        |parent| {
            assert_eq!(parent, directory.path());
            let current = std::fs::read(&destination).unwrap();
            events.borrow_mut().push(("dir", current));
            Ok(())
        },
    )
    .unwrap();

    assert_eq!(
        events.into_inner(),
        vec![
            ("file", b"old contents".to_vec()),
            ("dir", b"new contents".to_vec()),
        ]
    );
}

#[test]
fn durable_directory_sync_failure_is_reported_after_replacement() {
    let directory = TempDir::new().unwrap();
    let destination = directory.path().join("existing.xlsx");
    std::fs::write(&destination, b"old contents").unwrap();

    let error = atomic_write_file_with_sync(
        &destination,
        DURABLE,
        crate::save::SaveSymlinkPolicy::Follow,
        |file| {
            file.write_all(b"new contents")?;
            Ok(())
        },
        |_| Ok(()),
        |_| {
            Err(std::io::Error::new(
                std::io::ErrorKind::PermissionDenied,
                "injected directory sync failure",
            ))
        },
    )
    .unwrap_err();

    let Error::Io(io_error) = &error else {
        panic!("expected an I/O error, got {error:?}");
    };
    assert_eq!(io_error.kind(), std::io::ErrorKind::PermissionDenied);
    let message = error.to_string();
    assert!(
        message.contains(&format!("workbook saved to {}", destination.display())),
        "{message}"
    );
    assert!(message.contains("syncing the parent directory failed"));
    assert!(message.contains("injected directory sync failure"));
    assert!(message.contains("the new file may not survive a crash"));
    assert_eq!(std::fs::read(&destination).unwrap(), b"new contents");
    assert!(sheetkit_temporaries(directory.path()).is_empty());
}

#[test]
fn durable_file_sync_failure_preserves_destination() {
    let directory = TempDir::new().unwrap();
    let destination = directory.path().join("existing.xlsx");
    std::fs::write(&destination, b"old contents").unwrap();

    let error = atomic_write_file_with_sync(
        &destination,
        DURABLE,
        crate::save::SaveSymlinkPolicy::Follow,
        |file| {
            file.write_all(b"new contents")?;
            Ok(())
        },
        |_| Err(std::io::Error::other("injected file sync failure")),
        |_| panic!("directory sync must not run after a failed file sync"),
    )
    .unwrap_err();

    assert!(matches!(error, Error::Io(_)));
    assert_eq!(std::fs::read(&destination).unwrap(), b"old contents");
    assert_eq!(std::fs::read_dir(directory.path()).unwrap().count(), 1);
}

#[test]
fn write_failure_preserves_destination_in_both_modes() {
    for options in [crate::save::SaveOptions::default(), DURABLE] {
        let directory = TempDir::new().unwrap();
        let destination = directory.path().join("existing.xlsx");
        std::fs::write(&destination, b"old contents").unwrap();

        let error = atomic_write_file_with_sync(
            &destination,
            options,
            crate::save::SaveSymlinkPolicy::Follow,
            |file| {
                file.write_all(b"partial")?;
                Err(std::io::Error::other("injected write failure").into())
            },
            |_| panic!("file sync must not run after a failed write"),
            |_| panic!("directory sync must not run after a failed write"),
        )
        .unwrap_err();

        assert!(matches!(error, Error::Io(_)));
        assert_eq!(std::fs::read(&destination).unwrap(), b"old contents");
        assert_eq!(std::fs::read_dir(directory.path()).unwrap().count(), 1);
    }
}

#[test]
fn public_save_apis_apply_save_options() {
    let directory = TempDir::new().unwrap();
    let path = directory.path().join("book.xlsx");
    let workbook = Workbook::new();
    take_sync_calls();

    workbook.save(&path).unwrap();
    assert!(take_sync_calls().is_empty());
    workbook
        .save_with_limits(&path, crate::save::SaveLimits::default())
        .unwrap();
    assert!(take_sync_calls().is_empty());
    workbook
        .save_with_options(
            &path,
            crate::save::SaveLimits::default(),
            crate::save::SaveOptions::default(),
        )
        .unwrap();
    assert!(take_sync_calls().is_empty());

    workbook
        .save_with_options(&path, crate::save::SaveLimits::default(), DURABLE)
        .unwrap();
    assert_eq!(take_sync_calls(), expected_durable_syncs());
    Workbook::open(&path).unwrap();
}

#[cfg(feature = "encryption")]
#[test]
fn encrypted_save_applies_save_options() {
    let directory = TempDir::new().unwrap();
    let path = directory.path().join("secret.xlsx");
    let mut workbook = Workbook::new();
    workbook
        .set_cell_value("Sheet1", "A1", CellValue::String("hidden".into()))
        .unwrap();
    take_sync_calls();

    workbook.save_with_password(&path, "pw").unwrap();
    assert!(take_sync_calls().is_empty());

    workbook
        .save_with_password_with_options(
            &path,
            "pw",
            crate::crypt::CryptLimits::default(),
            crate::save::SaveLimits::default(),
            DURABLE,
        )
        .unwrap();
    assert_eq!(take_sync_calls(), expected_durable_syncs());
    let reopened = Workbook::open_with_password(&path, "pw").unwrap();
    assert_eq!(
        reopened.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("hidden".into())
    );
}

#[test]
fn test_vba_blob_none_for_plain_xlsx() {
    let wb = Workbook::new();
    assert!(wb.vba_blob.is_none());

    let buf = wb.save_to_buffer().unwrap();
    let wb2 = Workbook::open_from_buffer(&buf).unwrap();
    assert!(wb2.vba_blob.is_none());
}

#[test]
fn test_vba_blob_survives_roundtrip_with_identical_bytes() {
    use crate::workbook::open_options::{AuxParts, OpenOptions, ReadMode};

    let vba_data: Vec<u8> = (0..=255).cycle().take(1024).collect();
    let xlsm = build_xlsm_with_vba(&vba_data);

    let opts = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let wb = Workbook::open_from_buffer_with_options(&xlsm, &opts).unwrap();
    assert_eq!(wb.vba_blob.as_deref().unwrap(), &vba_data[..]);

    let saved = wb.save_to_buffer().unwrap();
    let cursor = std::io::Cursor::new(&saved);
    let mut archive = zip::ZipArchive::new(cursor).unwrap();

    let mut roundtripped = Vec::new();
    std::io::Read::read_to_end(
        &mut archive.by_name("xl/vbaProject.bin").unwrap(),
        &mut roundtripped,
    )
    .unwrap();
    assert_eq!(roundtripped, vba_data);
}

#[test]
fn test_vba_relationship_preserved_on_roundtrip() {
    let vba_data = b"VBA_BLOB";
    let xlsm = build_xlsm_with_vba(vba_data);

    let wb = Workbook::open_from_buffer(&xlsm).unwrap();
    let saved = wb.save_to_buffer().unwrap();

    let cursor = std::io::Cursor::new(&saved);
    let mut archive = zip::ZipArchive::new(cursor).unwrap();

    let rels: Relationships = read_xml_part(&mut archive, "xl/_rels/workbook.xml.rels").unwrap();
    let vba_rel = rels
        .relationships
        .iter()
        .find(|r| r.rel_type == VBA_PROJECT_REL_TYPE);
    assert!(vba_rel.is_some(), "VBA relationship must be preserved");
    assert_eq!(vba_rel.unwrap().target, "vbaProject.bin");
}

#[test]
fn test_vba_content_type_preserved_on_roundtrip() {
    let vba_data = b"VBA_BLOB";
    let xlsm = build_xlsm_with_vba(vba_data);

    let wb = Workbook::open_from_buffer(&xlsm).unwrap();
    let saved = wb.save_to_buffer().unwrap();

    let cursor = std::io::Cursor::new(&saved);
    let mut archive = zip::ZipArchive::new(cursor).unwrap();

    let ct: ContentTypes = read_xml_part(&mut archive, "[Content_Types].xml").unwrap();
    let vba_override = ct
        .overrides
        .iter()
        .find(|o| o.part_name == "/xl/vbaProject.bin");
    assert!(
        vba_override.is_some(),
        "VBA content type override must be preserved"
    );
    assert_eq!(vba_override.unwrap().content_type, VBA_PROJECT_CONTENT_TYPE);
}

#[test]
fn test_non_vba_save_has_no_vba_entries() {
    let wb = Workbook::new();
    let buf = wb.save_to_buffer().unwrap();

    let cursor = std::io::Cursor::new(&buf);
    let mut archive = zip::ZipArchive::new(cursor).unwrap();

    assert!(
        archive.by_name("xl/vbaProject.bin").is_err(),
        "plain xlsx must not contain vbaProject.bin"
    );

    let rels: Relationships = read_xml_part(&mut archive, "xl/_rels/workbook.xml.rels").unwrap();
    assert!(
        !rels
            .relationships
            .iter()
            .any(|r| r.rel_type == VBA_PROJECT_REL_TYPE),
        "plain xlsx must not have VBA relationship"
    );

    let ct: ContentTypes = read_xml_part(&mut archive, "[Content_Types].xml").unwrap();
    assert!(
        !ct.overrides
            .iter()
            .any(|o| o.content_type == VBA_PROJECT_CONTENT_TYPE),
        "plain xlsx must not have VBA content type override"
    );
}

#[test]
fn test_xlsm_format_detected_with_vba() {
    let vba_data = b"VBA_BLOB";
    let xlsm = build_xlsm_with_vba(vba_data);
    let wb = Workbook::open_from_buffer(&xlsm).unwrap();
    assert_eq!(wb.format(), WorkbookFormat::Xlsm);
}

#[test]
fn test_from_extension_recognized() {
    assert_eq!(
        WorkbookFormat::from_extension("xlsx"),
        Some(WorkbookFormat::Xlsx)
    );
    assert_eq!(
        WorkbookFormat::from_extension("xlsm"),
        Some(WorkbookFormat::Xlsm)
    );
    assert_eq!(
        WorkbookFormat::from_extension("xltx"),
        Some(WorkbookFormat::Xltx)
    );
    assert_eq!(
        WorkbookFormat::from_extension("xltm"),
        Some(WorkbookFormat::Xltm)
    );
    assert_eq!(
        WorkbookFormat::from_extension("xlam"),
        Some(WorkbookFormat::Xlam)
    );
}

#[test]
fn test_from_extension_case_insensitive() {
    assert_eq!(
        WorkbookFormat::from_extension("XLSX"),
        Some(WorkbookFormat::Xlsx)
    );
    assert_eq!(
        WorkbookFormat::from_extension("Xlsm"),
        Some(WorkbookFormat::Xlsm)
    );
    assert_eq!(
        WorkbookFormat::from_extension("XLTX"),
        Some(WorkbookFormat::Xltx)
    );
}

#[test]
fn test_from_extension_unrecognized() {
    assert_eq!(WorkbookFormat::from_extension("csv"), None);
    assert_eq!(WorkbookFormat::from_extension("xls"), None);
    assert_eq!(WorkbookFormat::from_extension("txt"), None);
    assert_eq!(WorkbookFormat::from_extension("pdf"), None);
    assert_eq!(WorkbookFormat::from_extension(""), None);
}

#[test]
fn test_save_unsupported_extension_csv() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("output.csv");
    let wb = Workbook::new();
    let result = wb.save(&path);
    assert!(matches!(result, Err(Error::UnsupportedFileExtension(ext)) if ext == "csv"));
}

#[test]
fn test_save_unsupported_extension_xls() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("output.xls");
    let wb = Workbook::new();
    let result = wb.save(&path);
    assert!(matches!(result, Err(Error::UnsupportedFileExtension(ext)) if ext == "xls"));
}

#[test]
fn test_save_unsupported_extension_unknown() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("output.foo");
    let wb = Workbook::new();
    let result = wb.save(&path);
    assert!(matches!(result, Err(Error::UnsupportedFileExtension(ext)) if ext == "foo"));
}

#[test]
fn test_save_no_extension_fails() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("noext");
    let wb = Workbook::new();
    let result = wb.save(&path);
    assert!(matches!(
        result,
        Err(Error::UnsupportedFileExtension(ext)) if ext.is_empty()
    ));
}

#[test]
fn test_save_as_xlsm_writes_xlsm_content_type() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("output.xlsm");
    let wb = Workbook::new();
    wb.save(&path).unwrap();

    let file = std::fs::File::open(&path).unwrap();
    let mut archive = zip::ZipArchive::new(file).unwrap();
    let ct: ContentTypes = read_xml_part(&mut archive, "[Content_Types].xml").unwrap();
    let wb_ct = ct
        .overrides
        .iter()
        .find(|o| o.part_name == "/xl/workbook.xml")
        .expect("workbook override must exist");
    assert_eq!(wb_ct.content_type, WorkbookFormat::Xlsm.content_type());
}

#[test]
fn test_save_as_xltx_writes_template_content_type() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("output.xltx");
    let wb = Workbook::new();
    wb.save(&path).unwrap();

    let file = std::fs::File::open(&path).unwrap();
    let mut archive = zip::ZipArchive::new(file).unwrap();
    let ct: ContentTypes = read_xml_part(&mut archive, "[Content_Types].xml").unwrap();
    let wb_ct = ct
        .overrides
        .iter()
        .find(|o| o.part_name == "/xl/workbook.xml")
        .expect("workbook override must exist");
    assert_eq!(wb_ct.content_type, WorkbookFormat::Xltx.content_type());
}

#[test]
fn test_save_as_xltm_writes_template_macro_content_type() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("output.xltm");
    let wb = Workbook::new();
    wb.save(&path).unwrap();

    let file = std::fs::File::open(&path).unwrap();
    let mut archive = zip::ZipArchive::new(file).unwrap();
    let ct: ContentTypes = read_xml_part(&mut archive, "[Content_Types].xml").unwrap();
    let wb_ct = ct
        .overrides
        .iter()
        .find(|o| o.part_name == "/xl/workbook.xml")
        .expect("workbook override must exist");
    assert_eq!(wb_ct.content_type, WorkbookFormat::Xltm.content_type());
}

#[test]
fn test_save_as_xlam_writes_addin_content_type() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("output.xlam");
    let wb = Workbook::new();
    wb.save(&path).unwrap();

    let file = std::fs::File::open(&path).unwrap();
    let mut archive = zip::ZipArchive::new(file).unwrap();
    let ct: ContentTypes = read_xml_part(&mut archive, "[Content_Types].xml").unwrap();
    let wb_ct = ct
        .overrides
        .iter()
        .find(|o| o.part_name == "/xl/workbook.xml")
        .expect("workbook override must exist");
    assert_eq!(wb_ct.content_type, WorkbookFormat::Xlam.content_type());
}

#[test]
fn test_save_extension_overrides_stored_format() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("output.xlsm");

    // Workbook has Xlsx format stored, but saved as .xlsm
    let wb = Workbook::new();
    assert_eq!(wb.format(), WorkbookFormat::Xlsx);
    wb.save(&path).unwrap();

    let file = std::fs::File::open(&path).unwrap();
    let mut archive = zip::ZipArchive::new(file).unwrap();
    let ct: ContentTypes = read_xml_part(&mut archive, "[Content_Types].xml").unwrap();
    let wb_ct = ct
        .overrides
        .iter()
        .find(|o| o.part_name == "/xl/workbook.xml")
        .expect("workbook override must exist");
    assert_eq!(
        wb_ct.content_type,
        WorkbookFormat::Xlsm.content_type(),
        "extension .xlsm must override stored Xlsx format"
    );
}

#[test]
fn test_save_to_buffer_preserves_stored_format() {
    let mut wb = Workbook::new();
    wb.set_format(WorkbookFormat::Xltx);

    let buf = wb.save_to_buffer().unwrap();
    let wb2 = Workbook::open_from_buffer(&buf).unwrap();
    assert_eq!(
        wb2.format(),
        WorkbookFormat::Xltx,
        "save_to_buffer must use the stored format, not infer from extension"
    );
}

#[test]
fn test_sheet_rows_limits_rows_read() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("sheet_rows.xlsx");

    let mut wb = Workbook::new();
    for i in 1..=20 {
        let cell = format!("A{}", i);
        wb.set_cell_value("Sheet1", &cell, CellValue::Number(i as f64))
            .unwrap();
    }
    wb.save(&path).unwrap();

    let opts = OpenOptions::new().sheet_rows(5);
    let wb2 = Workbook::open_with_options(&path, &opts).unwrap();

    // First 5 rows should be present
    for i in 1..=5 {
        let cell = format!("A{}", i);
        assert_eq!(
            wb2.get_cell_value("Sheet1", &cell).unwrap(),
            CellValue::Number(i as f64)
        );
    }

    // Rows 6+ should return Empty
    for i in 6..=20 {
        let cell = format!("A{}", i);
        assert_eq!(
            wb2.get_cell_value("Sheet1", &cell).unwrap(),
            CellValue::Empty
        );
    }
}

#[test]
fn test_sheet_rows_with_buffer() {
    let mut wb = Workbook::new();
    for i in 1..=10 {
        let cell = format!("A{}", i);
        wb.set_cell_value("Sheet1", &cell, CellValue::Number(i as f64))
            .unwrap();
    }
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().sheet_rows(3);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();

    assert_eq!(
        wb2.get_cell_value("Sheet1", "A3").unwrap(),
        CellValue::Number(3.0)
    );
    assert_eq!(
        wb2.get_cell_value("Sheet1", "A4").unwrap(),
        CellValue::Empty
    );
}

#[test]
fn test_save_xlsx_preserves_existing_behavior() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("preserved.xlsx");

    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("hello".to_string()))
        .unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(wb2.format(), WorkbookFormat::Xlsx);
    assert_eq!(wb2.sheet_names(), vec!["Sheet1"]);
    assert_eq!(
        wb2.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("hello".to_string())
    );
}

#[test]
fn test_selective_sheet_parsing() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("selective.xlsx");

    let mut wb = Workbook::new();
    wb.new_sheet("Sales").unwrap();
    wb.new_sheet("Data").unwrap();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("Sheet1 data".to_string()))
        .unwrap();
    wb.set_cell_value("Sales", "A1", CellValue::String("Sales data".to_string()))
        .unwrap();
    wb.set_cell_value("Data", "A1", CellValue::String("Data data".to_string()))
        .unwrap();
    wb.save(&path).unwrap();

    let opts = OpenOptions::new().sheets(vec!["Sales".to_string()]);
    let wb2 = Workbook::open_with_options(&path, &opts).unwrap();

    // All sheets exist in the workbook
    assert_eq!(wb2.sheet_names(), vec!["Sheet1", "Sales", "Data"]);

    // Only Sales should have data
    assert_eq!(
        wb2.get_cell_value("Sales", "A1").unwrap(),
        CellValue::String("Sales data".to_string())
    );

    // Sheet1 and Data were not parsed, so they should be empty
    assert_eq!(
        wb2.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::Empty
    );
    assert_eq!(wb2.get_cell_value("Data", "A1").unwrap(), CellValue::Empty);
}

#[test]
fn test_selective_sheets_multiple() {
    let mut wb = Workbook::new();
    wb.new_sheet("Alpha").unwrap();
    wb.new_sheet("Beta").unwrap();
    wb.set_cell_value("Sheet1", "A1", CellValue::Number(1.0))
        .unwrap();
    wb.set_cell_value("Alpha", "A1", CellValue::Number(2.0))
        .unwrap();
    wb.set_cell_value("Beta", "A1", CellValue::Number(3.0))
        .unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().sheets(vec!["Sheet1".to_string(), "Beta".to_string()]);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();

    assert_eq!(
        wb2.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::Number(1.0)
    );
    assert_eq!(wb2.get_cell_value("Alpha", "A1").unwrap(), CellValue::Empty);
    assert_eq!(
        wb2.get_cell_value("Beta", "A1").unwrap(),
        CellValue::Number(3.0)
    );
}

#[test]
fn test_save_does_not_mutate_stored_format() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("test.xlsm");
    let wb = Workbook::new();
    assert_eq!(wb.format(), WorkbookFormat::Xlsx);
    wb.save(&path).unwrap();
    // The save call takes &self, so the stored format is unchanged.
    assert_eq!(wb.format(), WorkbookFormat::Xlsx);
}

#[test]
fn test_max_zip_entries_exceeded() {
    let wb = Workbook::new();
    let buf = wb.save_to_buffer().unwrap();

    // A basic workbook has at least 8 ZIP entries -- set limit to 2
    let opts = OpenOptions::new().max_zip_entries(2);
    let result = Workbook::open_from_buffer_with_options(&buf, &opts);
    let Err(Error::ResourceLimitExceeded(metadata)) = result else {
        panic!("expected an entry count resource error");
    };
    assert_eq!(metadata.dimension(), crate::ResourceDimension::EntryCount);
}

#[test]
fn test_max_zip_entries_within_limit() {
    let wb = Workbook::new();
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().max_zip_entries(1000);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    assert_eq!(wb2.sheet_names(), vec!["Sheet1"]);
}

#[test]
fn test_max_unzip_size_exceeded() {
    let mut wb = Workbook::new();
    // Write enough data so the decompressed size is non-trivial
    for i in 1..=100 {
        let cell = format!("A{}", i);
        wb.set_cell_value(
            "Sheet1",
            &cell,
            CellValue::String("long_value_for_size_check".repeat(10)),
        )
        .unwrap();
    }
    let buf = wb.save_to_buffer().unwrap();

    // Set a very small decompressed size limit
    let opts = OpenOptions::new().max_unzip_size(100);
    let result = Workbook::open_from_buffer_with_options(&buf, &opts);
    let Err(Error::ResourceLimitExceeded(metadata)) = result else {
        panic!("expected an aggregate declared bytes resource error");
    };
    assert_eq!(
        metadata.dimension(),
        crate::ResourceDimension::AggregateDeclaredBytes
    );
}

#[test]
fn test_max_unzip_size_within_limit() {
    let wb = Workbook::new();
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().max_unzip_size(1_000_000_000);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    assert_eq!(wb2.sheet_names(), vec!["Sheet1"]);
}

#[test]
fn test_combined_options() {
    let mut wb = Workbook::new();
    wb.new_sheet("Parsed").unwrap();
    wb.new_sheet("Skipped").unwrap();
    for i in 1..=10 {
        let cell = format!("A{}", i);
        wb.set_cell_value("Parsed", &cell, CellValue::Number(i as f64))
            .unwrap();
        wb.set_cell_value("Skipped", &cell, CellValue::Number(i as f64))
            .unwrap();
    }
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new()
        .sheets(vec!["Parsed".to_string()])
        .sheet_rows(3);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();

    // Parsed sheet has only 3 rows
    assert_eq!(
        wb2.get_cell_value("Parsed", "A3").unwrap(),
        CellValue::Number(3.0)
    );
    assert_eq!(
        wb2.get_cell_value("Parsed", "A4").unwrap(),
        CellValue::Empty
    );

    // Skipped sheet is empty
    assert_eq!(
        wb2.get_cell_value("Skipped", "A1").unwrap(),
        CellValue::Empty
    );
}

#[test]
fn test_sheet_rows_zero_means_no_rows() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::Number(1.0))
        .unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().sheet_rows(0);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    assert_eq!(
        wb2.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::Empty
    );
}

#[test]
fn test_selective_sheet_parsing_preserves_unparsed_sheets_on_save() {
    let dir = TempDir::new().unwrap();
    let path1 = dir.path().join("original.xlsx");
    let path2 = dir.path().join("resaved.xlsx");

    // Create a workbook with 3 sheets, each with distinct data.
    let mut wb = Workbook::new();
    wb.new_sheet("Sales").unwrap();
    wb.new_sheet("Data").unwrap();
    wb.set_cell_value(
        "Sheet1",
        "A1",
        CellValue::String("Sheet1 value".to_string()),
    )
    .unwrap();
    wb.set_cell_value("Sheet1", "B2", CellValue::Number(100.0))
        .unwrap();
    wb.set_cell_value("Sales", "A1", CellValue::String("Sales value".to_string()))
        .unwrap();
    wb.set_cell_value("Sales", "C3", CellValue::Number(200.0))
        .unwrap();
    wb.set_cell_value("Data", "A1", CellValue::String("Data value".to_string()))
        .unwrap();
    wb.set_cell_value("Data", "D4", CellValue::Bool(true))
        .unwrap();
    wb.save(&path1).unwrap();

    // Reopen with only Sheet1 parsed.
    let opts = OpenOptions::new().sheets(vec!["Sheet1".to_string()]);
    let wb2 = Workbook::open_with_options(&path1, &opts).unwrap();

    // Verify Sheet1 was parsed.
    assert_eq!(
        wb2.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("Sheet1 value".to_string())
    );

    // Save to a new file.
    wb2.save(&path2).unwrap();

    // Reopen the resaved file with all sheets parsed.
    let wb3 = Workbook::open(&path2).unwrap();
    assert_eq!(wb3.sheet_names(), vec!["Sheet1", "Sales", "Data"]);

    // Sheet1 data should be intact.
    assert_eq!(
        wb3.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("Sheet1 value".to_string())
    );
    assert_eq!(
        wb3.get_cell_value("Sheet1", "B2").unwrap(),
        CellValue::Number(100.0)
    );

    // Sales data should be preserved from raw XML.
    assert_eq!(
        wb3.get_cell_value("Sales", "A1").unwrap(),
        CellValue::String("Sales value".to_string())
    );
    assert_eq!(
        wb3.get_cell_value("Sales", "C3").unwrap(),
        CellValue::Number(200.0)
    );

    // Data sheet should be preserved from raw XML.
    assert_eq!(
        wb3.get_cell_value("Data", "A1").unwrap(),
        CellValue::String("Data value".to_string())
    );
    assert_eq!(
        wb3.get_cell_value("Data", "D4").unwrap(),
        CellValue::Bool(true)
    );
}

#[test]
fn test_open_from_buffer_with_options_backwards_compatible() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("Hello".to_string()))
        .unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let wb2 = Workbook::open_from_buffer(&buf).unwrap();
    assert_eq!(
        wb2.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("Hello".to_string())
    );
}

use crate::workbook::open_options::ReadMode;

#[test]
fn test_readfast_open_reads_cell_data() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("Hello".to_string()))
        .unwrap();
    wb.set_cell_value("Sheet1", "B2", CellValue::Number(42.0))
        .unwrap();
    wb.set_cell_value("Sheet1", "C3", CellValue::Bool(true))
        .unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    assert_eq!(wb2.sheet_names(), vec!["Sheet1"]);
    assert_eq!(
        wb2.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("Hello".to_string())
    );
    assert_eq!(
        wb2.get_cell_value("Sheet1", "B2").unwrap(),
        CellValue::Number(42.0)
    );
    assert_eq!(
        wb2.get_cell_value("Sheet1", "C3").unwrap(),
        CellValue::Bool(true)
    );
}

#[test]
fn test_readfast_open_multi_sheet() {
    let mut wb = Workbook::new();
    wb.new_sheet("Sheet2").unwrap();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("S1".to_string()))
        .unwrap();
    wb.set_cell_value("Sheet2", "A1", CellValue::String("S2".to_string()))
        .unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    assert_eq!(wb2.sheet_names(), vec!["Sheet1", "Sheet2"]);
    assert_eq!(
        wb2.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("S1".to_string())
    );
    assert_eq!(
        wb2.get_cell_value("Sheet2", "A1").unwrap(),
        CellValue::String("S2".to_string())
    );
}

#[test]
fn test_readfast_skips_comments() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("data".to_string()))
        .unwrap();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Tester".to_string(),
            text: "A test comment".to_string(),
        },
    )
    .unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let mut wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();

    // Cell data is readable.
    assert_eq!(
        wb2.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("data".to_string())
    );
    // Comments are hydrated on demand from deferred parts.
    let comments = wb2.get_comments("Sheet1").unwrap();
    assert_eq!(comments.len(), 1);
    assert_eq!(comments[0].text, "A test comment");
}

#[test]
fn test_readfast_get_doc_properties_without_mutation() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::Number(1.0))
        .unwrap();
    wb.set_doc_props(crate::doc_props::DocProperties {
        title: Some("Test Title".to_string()),
        ..Default::default()
    });
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();

    // Cell data is readable.
    assert_eq!(
        wb2.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::Number(1.0)
    );
    // Doc properties should be readable directly from deferred parts.
    let props = wb2.get_doc_props();
    assert_eq!(props.title.as_deref(), Some("Test Title"));
}

#[test]
fn test_readfast_save_roundtrip_preserves_all_parts() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("data".to_string()))
        .unwrap();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Tester".to_string(),
            text: "A comment".to_string(),
        },
    )
    .unwrap();
    wb.set_doc_props(crate::doc_props::DocProperties {
        title: Some("Title".to_string()),
        ..Default::default()
    });
    let buf = wb.save_to_buffer().unwrap();

    // Open in Lazy mode.
    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    let saved = wb2.save_to_buffer().unwrap();

    // Re-open in Eager mode and verify all parts were preserved.
    let mut wb3 = Workbook::open_from_buffer(&saved).unwrap();
    assert_eq!(
        wb3.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("data".to_string())
    );
    let comments = wb3.get_comments("Sheet1").unwrap();
    assert_eq!(comments.len(), 1);
    assert_eq!(comments[0].text, "A comment");
    let props = wb3.get_doc_props();
    assert_eq!(props.title, Some("Title".to_string()));
}

#[test]
fn test_readfast_with_sheet_rows_limit() {
    let mut wb = Workbook::new();
    for i in 1..=100 {
        wb.set_cell_value("Sheet1", &format!("A{}", i), CellValue::Number(i as f64))
            .unwrap();
    }
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().read_mode(ReadMode::Lazy).sheet_rows(10);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    let rows = wb2.get_rows("Sheet1").unwrap();
    assert_eq!(rows.len(), 10);
}

#[test]
fn test_readfast_with_sheets_filter() {
    let mut wb = Workbook::new();
    wb.new_sheet("Sheet2").unwrap();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("S1".to_string()))
        .unwrap();
    wb.set_cell_value("Sheet2", "A1", CellValue::String("S2".to_string()))
        .unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new()
        .read_mode(ReadMode::Lazy)
        .sheets(vec!["Sheet2".to_string()]);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    assert_eq!(wb2.sheet_names(), vec!["Sheet1", "Sheet2"]);
    assert_eq!(
        wb2.get_cell_value("Sheet2", "A1").unwrap(),
        CellValue::String("S2".to_string())
    );
    // Sheet1 was not parsed, should return empty.
    assert_eq!(
        wb2.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::Empty
    );
}

#[test]
fn test_readfast_preserves_styles() {
    let mut wb = Workbook::new();
    let style_id = wb
        .add_style(&crate::style::Style {
            font: Some(crate::style::FontStyle {
                bold: true,
                ..Default::default()
            }),
            ..Default::default()
        })
        .unwrap();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("bold".to_string()))
        .unwrap();
    wb.set_cell_style("Sheet1", "A1", style_id).unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    let sid = wb2.get_cell_style("Sheet1", "A1").unwrap();
    assert!(sid.is_some());
    let style = crate::style::get_style(&wb2.stylesheet, sid.unwrap());
    assert!(style.is_some());
    assert!(style.unwrap().font.map_or(false, |f| f.bold));
}

#[test]
fn test_readfast_full_mode_unchanged() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("test".to_string()))
        .unwrap();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Author".to_string(),
            text: "comment text".to_string(),
        },
    )
    .unwrap();
    let buf = wb.save_to_buffer().unwrap();

    // Eager mode: everything should be parsed.
    let opts = OpenOptions::new().read_mode(ReadMode::Eager);
    let mut wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    let comments = wb2.get_comments("Sheet1").unwrap();
    assert_eq!(comments.len(), 1);
}

#[test]
fn test_readfast_open_from_file() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("readfast_test.xlsx");

    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("file test".to_string()))
        .unwrap();
    wb.save(&path).unwrap();

    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let wb2 = Workbook::open_with_options(&path, &opts).unwrap();
    assert_eq!(
        wb2.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("file test".to_string())
    );
}

#[test]
fn test_readfast_roundtrip_with_custom_zip_entries() {
    let buf = create_xlsx_with_custom_entries();

    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let wb = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("hello".to_string())
    );

    let saved = wb.save_to_buffer().unwrap();
    let cursor = std::io::Cursor::new(&saved);
    let mut archive = zip::ZipArchive::new(cursor).unwrap();

    // Custom entries should be preserved through Lazy open/save.
    let mut custom_xml = String::new();
    std::io::Read::read_to_string(
        &mut archive.by_name("customXml/item1.xml").unwrap(),
        &mut custom_xml,
    )
    .unwrap();
    assert_eq!(custom_xml, "<custom>data1</custom>");

    let mut printer = Vec::new();
    std::io::Read::read_to_end(
        &mut archive
            .by_name("xl/printerSettings/printerSettings1.bin")
            .unwrap(),
        &mut printer,
    )
    .unwrap();
    assert_eq!(printer, b"\x00\x01\x02\x03PRINTER");
}

#[test]
fn test_readfast_deferred_parts_not_empty_when_auxiliary_exist() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("data".to_string()))
        .unwrap();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Tester".to_string(),
            text: "comment".to_string(),
        },
    )
    .unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    // When auxiliary parts exist, they should be captured in deferred_parts.
    assert!(
        wb2.deferred_parts.has_any(),
        "deferred_parts should contain skipped auxiliary parts"
    );
}

#[test]
fn test_readfast_eager_mode_has_no_deferred_parts() {
    use crate::workbook::open_options::{AuxParts, OpenOptions, ReadMode};

    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("data".to_string()))
        .unwrap();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Tester".to_string(),
            text: "comment".to_string(),
        },
    )
    .unwrap();
    let buf = wb.save_to_buffer().unwrap();

    // Eager mode: deferred_parts should be empty.
    let opts = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    assert!(
        !wb2.deferred_parts.has_any(),
        "Eager mode should not have deferred parts"
    );
}

#[test]
fn test_readfast_table_parts_preserved_on_roundtrip() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("Name".to_string()))
        .unwrap();
    wb.set_cell_value("Sheet1", "B1", CellValue::String("Value".to_string()))
        .unwrap();
    wb.set_cell_value("Sheet1", "A2", CellValue::String("Alice".to_string()))
        .unwrap();
    wb.set_cell_value("Sheet1", "B2", CellValue::Number(10.0))
        .unwrap();
    wb.add_table(
        "Sheet1",
        &crate::table::TableConfig {
            name: "Table1".to_string(),
            display_name: "Table1".to_string(),
            range: "A1:B2".to_string(),
            columns: vec![
                crate::table::TableColumn {
                    name: "Name".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
                crate::table::TableColumn {
                    name: "Value".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
            ],
            ..Default::default()
        },
    )
    .unwrap();
    let buf = wb.save_to_buffer().unwrap();

    // Open in Lazy mode and save.
    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    let saved = wb2.save_to_buffer().unwrap();

    // Re-open in Eager mode and verify the table survived the round-trip.
    let wb3 = Workbook::open_from_buffer(&saved).unwrap();
    let tables = wb3.get_tables("Sheet1").unwrap();
    assert_eq!(tables.len(), 1);
    assert_eq!(tables[0].name, "Table1");
}

#[test]
fn malformed_cell_structure_fails_in_eager_lazy_and_stream_modes() {
    let mut workbook = Workbook::new();
    workbook.set_cell_value("Sheet1", "A1", 1.0).unwrap();
    let base = workbook.save_to_buffer().unwrap();
    let sheet_path = "xl/worksheets/sheet1.xml";
    let malformed = String::from_utf8(zip_part(&base, sheet_path))
        .unwrap()
        .replacen("r=\"A1\"", "r=\"A2\"", 1);
    let input = rewrite_zip_parts(&base, &[(sheet_path, Some(malformed.into_bytes()))]);
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("malformed-cell.xlsx");
    std::fs::write(&path, &input).unwrap();

    let assert_invalid = |result: Result<Workbook>| match result {
        Err(error) => assert!(matches!(error, Error::InvalidCellReference(_))),
        Ok(workbook) => {
            let error = workbook.get_cell_value("Sheet1", "A1").unwrap_err();
            assert!(matches!(error, Error::InvalidCellReference(_)));
        }
    };

    for mode in [ReadMode::Eager, ReadMode::Lazy, ReadMode::Stream] {
        let options = OpenOptions::new().read_mode(mode);
        assert_invalid(Workbook::open_from_buffer_with_options(&input, &options));
        assert_invalid(Workbook::open_with_options(&path, &options));
    }
}

#[test]
fn table_ownership_fails_closed_in_every_read_mode() {
    let mut workbook = Workbook::new();
    workbook
        .add_table(
            "Sheet1",
            &crate::table::TableConfig {
                name: "Table1".to_string(),
                display_name: "Table1".to_string(),
                range: "A1:B2".to_string(),
                columns: vec![
                    crate::table::TableColumn {
                        name: "Name".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                    crate::table::TableColumn {
                        name: "Value".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                ],
                ..Default::default()
            },
        )
        .unwrap();
    let base = workbook.save_to_buffer().unwrap();
    let relationships_path = "xl/worksheets/_rels/sheet1.xml.rels";
    let relationships_xml = zip_part(&base, relationships_path);
    let relationships: Relationships = deserialize_xml_bytes(&relationships_xml).unwrap();
    let table_relationship_id = relationships
        .relationships
        .iter()
        .find(|relationship| relationship.rel_type == rel_types::TABLE)
        .unwrap()
        .id
        .clone();
    let sheet_path = "xl/worksheets/sheet1.xml";
    let sheet_xml = String::from_utf8(zip_part(&base, sheet_path)).unwrap();
    let table_parts = format!(
        "<tableParts count=\"1\"><tablePart r:id=\"{table_relationship_id}\"/></tableParts>"
    );
    assert!(sheet_xml.contains(&table_parts));

    let mut orphan = relationships.clone();
    orphan
        .relationships
        .retain(|relationship| relationship.rel_type != rel_types::TABLE);
    let orphan = rewrite_zip_parts(
        &base,
        &[(
            relationships_path,
            Some(serialize_xml(&orphan).unwrap().into_bytes()),
        )],
    );

    let mut external = relationships.clone();
    external
        .relationships
        .iter_mut()
        .find(|relationship| relationship.rel_type == rel_types::TABLE)
        .unwrap()
        .target_mode = Some("External".to_string());
    let external = rewrite_zip_parts(
        &base,
        &[(
            relationships_path,
            Some(serialize_xml(&external).unwrap().into_bytes()),
        )],
    );

    let mut traversal = relationships.clone();
    traversal
        .relationships
        .iter_mut()
        .find(|relationship| relationship.rel_type == rel_types::TABLE)
        .unwrap()
        .target = "../../../tables/table1.xml".to_string();
    let traversal = rewrite_zip_parts(
        &base,
        &[(
            relationships_path,
            Some(serialize_xml(&traversal).unwrap().into_bytes()),
        )],
    );

    let mut duplicate = relationships;
    let mut duplicate_relationship = duplicate
        .relationships
        .iter()
        .find(|relationship| relationship.rel_type == rel_types::TABLE)
        .unwrap()
        .clone();
    duplicate_relationship.id = "duplicateTableOwner".to_string();
    duplicate.relationships.push(duplicate_relationship);
    let duplicate = rewrite_zip_parts(
        &base,
        &[(
            relationships_path,
            Some(serialize_xml(&duplicate).unwrap().into_bytes()),
        )],
    );

    let missing = rewrite_zip_parts(&base, &[("xl/tables/table1.xml", None)]);

    let missing_table_parts = rewrite_zip_parts(
        &base,
        &[(
            sheet_path,
            Some(sheet_xml.replacen(&table_parts, "", 1).into_bytes()),
        )],
    );
    let unknown_table_part = rewrite_zip_parts(
        &base,
        &[(
            sheet_path,
            Some(
                sheet_xml
                    .replacen(
                        &format!("r:id=\"{table_relationship_id}\""),
                        "r:id=\"unknownTableRelationship\"",
                        1,
                    )
                    .into_bytes(),
            ),
        )],
    );
    let duplicate_table_part = rewrite_zip_parts(
        &base,
        &[(
            sheet_path,
            Some(
                sheet_xml
                    .replacen(
                        &format!("<tablePart r:id=\"{table_relationship_id}\"/>"),
                        &format!(
                            "<tablePart r:id=\"{table_relationship_id}\"/><tablePart r:id=\"{table_relationship_id}\"/>"
                        ),
                        1,
                    )
                    .into_bytes(),
            ),
        )],
    );
    let mismatched_table_part_count = rewrite_zip_parts(
        &base,
        &[(
            sheet_path,
            Some(
                sheet_xml
                    .replacen("<tableParts count=\"1\">", "<tableParts count=\"2\">", 1)
                    .into_bytes(),
            ),
        )],
    );
    let foreign_table_parts_xml = sheet_xml
        .replacen("<worksheet ", "<worksheet xmlns:f=\"urn:foreign\" ", 1)
        .replacen(
            &table_parts,
            &format!(
                "<f:tableParts count=\"1\"><f:tablePart f:id=\"{table_relationship_id}\"/></f:tableParts>"
            ),
            1,
        );
    let foreign_table_parts = rewrite_zip_parts(
        &base,
        &[(sheet_path, Some(foreign_table_parts_xml.into_bytes()))],
    );
    let expanded_table_part = rewrite_zip_parts(
        &base,
        &[(
            sheet_path,
            Some(
                sheet_xml
                    .replacen(
                        &format!("<tablePart r:id=\"{table_relationship_id}\"/>"),
                        &format!("<tablePart r:id=\"{table_relationship_id}\"></tablePart>"),
                        1,
                    )
                    .into_bytes(),
            ),
        )],
    );
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("invalid-table-owner.xlsx");

    for input in [
        &orphan,
        &external,
        &traversal,
        &duplicate,
        &missing,
        &missing_table_parts,
        &unknown_table_part,
        &duplicate_table_part,
        &mismatched_table_part_count,
        &foreign_table_parts,
    ] {
        std::fs::write(&path, input).unwrap();
        for mode in [ReadMode::Eager, ReadMode::Lazy, ReadMode::Stream] {
            let options = OpenOptions::new().read_mode(mode);
            assert!(Workbook::open_from_buffer_with_options(input, &options).is_err());
            assert!(Workbook::open_with_options(&path, &options).is_err());
        }
    }

    std::fs::write(&path, &expanded_table_part).unwrap();
    for mode in [ReadMode::Eager, ReadMode::Lazy, ReadMode::Stream] {
        let options = OpenOptions::new().read_mode(mode);
        Workbook::open_from_buffer_with_options(&expanded_table_part, &options).unwrap();
        Workbook::open_with_options(&path, &options).unwrap();
    }
}

#[test]
fn test_readfast_delete_table_with_other_deferred_cleans_references() {
    use std::io::Read as _;

    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("Name".to_string()))
        .unwrap();
    wb.set_cell_value("Sheet1", "B1", CellValue::String("Value".to_string()))
        .unwrap();
    wb.set_cell_value("Sheet1", "A2", CellValue::String("Alice".to_string()))
        .unwrap();
    wb.set_cell_value("Sheet1", "B2", CellValue::Number(10.0))
        .unwrap();
    wb.add_table(
        "Sheet1",
        &crate::table::TableConfig {
            name: "Table1".to_string(),
            display_name: "Table1".to_string(),
            range: "A1:B2".to_string(),
            columns: vec![
                crate::table::TableColumn {
                    name: "Name".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
                crate::table::TableColumn {
                    name: "Value".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
            ],
            ..Default::default()
        },
    )
    .unwrap();
    // Keep another deferred category so has_deferred remains true in Lazy mode.
    wb.set_doc_props(crate::doc_props::DocProperties {
        title: Some("Keep deferred".to_string()),
        ..Default::default()
    });
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let mut wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    wb2.delete_table("Sheet1", "Table1").unwrap();
    let saved = wb2.save_to_buffer().unwrap();

    let wb3 = Workbook::open_from_buffer(&saved).unwrap();
    assert!(wb3.get_tables("Sheet1").unwrap().is_empty());

    let cursor = std::io::Cursor::new(saved);
    let mut archive = zip::ZipArchive::new(cursor).unwrap();

    let mut ct_xml = String::new();
    archive
        .by_name("[Content_Types].xml")
        .unwrap()
        .read_to_string(&mut ct_xml)
        .unwrap();
    assert!(
        !ct_xml.contains("/xl/tables/table1.xml"),
        "content types must not reference the deleted table part"
    );
    assert!(
        !ct_xml.contains(mime_types::TABLE),
        "content types must not keep table override after deletion"
    );

    let mut rels_xml = String::new();
    archive
        .by_name("xl/worksheets/_rels/sheet1.xml.rels")
        .unwrap()
        .read_to_string(&mut rels_xml)
        .unwrap();
    assert!(
        !rels_xml.contains(rel_types::TABLE),
        "worksheet rels must not contain table relationship after deletion"
    );

    let mut sheet_xml = String::new();
    archive
        .by_name("xl/worksheets/sheet1.xml")
        .unwrap()
        .read_to_string(&mut sheet_xml)
        .unwrap();
    assert!(
        !sheet_xml.contains("tableParts"),
        "worksheet XML must not contain tableParts after deletion"
    );
}

#[test]
fn test_readfast_add_comment_then_save_no_duplicate() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("data".to_string()))
        .unwrap();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Tester".to_string(),
            text: "Original comment".to_string(),
        },
    )
    .unwrap();
    let buf = wb.save_to_buffer().unwrap();

    // Open in Lazy mode, add a new comment, and save.
    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let mut wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    wb2.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "B1".to_string(),
            author: "Tester".to_string(),
            text: "New comment".to_string(),
        },
    )
    .unwrap();
    // This must not fail with a duplicate ZIP entry error.
    let saved = wb2.save_to_buffer().unwrap();

    // Re-open and verify both old and new comments are present.
    let mut wb3 = Workbook::open_from_buffer(&saved).unwrap();
    let comments = wb3.get_comments("Sheet1").unwrap();
    assert!(
        comments.iter().any(|c| c.text == "New comment"),
        "New comment should be present after Lazy + add_comment round-trip"
    );
    assert!(
        comments.iter().any(|c| c.text == "Original comment"),
        "Original comment must be preserved after Lazy + add_comment round-trip"
    );
    assert_eq!(
        comments.len(),
        2,
        "Both original and new comments must survive"
    );
}

#[test]
fn test_readfast_add_comment_preserves_existing_comments() {
    // Regression test: opening with Lazy mode, adding a comment, and saving
    // must not drop pre-existing comments.
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("data".to_string()))
        .unwrap();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Alice".to_string(),
            text: "First comment".to_string(),
        },
    )
    .unwrap();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "B2".to_string(),
            author: "Bob".to_string(),
            text: "Second comment".to_string(),
        },
    )
    .unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let mut wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();

    // Add a third comment.
    wb2.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "C3".to_string(),
            author: "Charlie".to_string(),
            text: "Third comment".to_string(),
        },
    )
    .unwrap();
    let saved = wb2.save_to_buffer().unwrap();

    let mut wb3 = Workbook::open_from_buffer(&saved).unwrap();
    let comments = wb3.get_comments("Sheet1").unwrap();
    assert_eq!(comments.len(), 3, "All three comments must be present");
    assert!(comments
        .iter()
        .any(|c| c.cell == "A1" && c.text == "First comment"));
    assert!(comments
        .iter()
        .any(|c| c.cell == "B2" && c.text == "Second comment"));
    assert!(comments
        .iter()
        .any(|c| c.cell == "C3" && c.text == "Third comment"));
}

#[test]
fn test_readfast_get_comments_hydrates_deferred() {
    // get_comments should return deferred comments even if no mutation occurred.
    let mut wb = Workbook::new();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Author".to_string(),
            text: "Deferred comment".to_string(),
        },
    )
    .unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let mut wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();

    // get_comments should hydrate and return the deferred comment.
    let comments = wb2.get_comments("Sheet1").unwrap();
    assert_eq!(comments.len(), 1);
    assert_eq!(comments[0].cell, "A1");
    assert_eq!(comments[0].text, "Deferred comment");
}

#[test]
fn test_readfast_remove_comment_hydrates_first() {
    // remove_comment on a Lazy workbook must hydrate deferred comments,
    // then remove only the target comment, preserving others.
    let mut wb = Workbook::new();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Alice".to_string(),
            text: "Keep me".to_string(),
        },
    )
    .unwrap();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "B2".to_string(),
            author: "Bob".to_string(),
            text: "Remove me".to_string(),
        },
    )
    .unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let mut wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    wb2.remove_comment("Sheet1", "B2").unwrap();

    let saved = wb2.save_to_buffer().unwrap();
    let mut wb3 = Workbook::open_from_buffer(&saved).unwrap();
    let comments = wb3.get_comments("Sheet1").unwrap();
    assert_eq!(comments.len(), 1);
    assert_eq!(comments[0].cell, "A1");
    assert_eq!(comments[0].text, "Keep me");
}

#[test]
fn test_readfast_add_comment_no_preexisting_comments() {
    // Adding a comment to a sheet that had no comments when opened in Lazy mode
    // must create proper relationships and content types on save, even when
    // deferred_parts is non-empty due to other auxiliary parts (e.g. doc props).
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("data".to_string()))
        .unwrap();
    // Add doc props so that Lazy mode will have non-empty deferred_parts.
    wb.set_doc_props(crate::doc_props::DocProperties {
        title: Some("Trigger deferred".to_string()),
        ..Default::default()
    });
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let mut wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    wb2.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Newcomer".to_string(),
            text: "Brand new comment".to_string(),
        },
    )
    .unwrap();

    let saved = wb2.save_to_buffer().unwrap();

    // Verify the comment is readable after re-open.
    let mut wb3 = Workbook::open_from_buffer(&saved).unwrap();
    let comments = wb3.get_comments("Sheet1").unwrap();
    assert_eq!(comments.len(), 1);
    assert_eq!(comments[0].text, "Brand new comment");

    // Verify the ZIP contains the comment XML and VML parts.
    let reader = std::io::Cursor::new(&saved);
    let mut archive = zip::ZipArchive::new(reader).unwrap();
    assert!(
        archive.by_name("xl/comments1.xml").is_ok(),
        "comments1.xml must be present"
    );
    assert!(
        archive.by_name("xl/drawings/vmlDrawing1.vml").is_ok(),
        "vmlDrawing1.vml must be present for the comment"
    );
}

#[test]
fn test_readfast_add_comment_vml_roundtrip() {
    // Verify that VML parts are correct after Lazy hydration + add comment.
    let mut wb = Workbook::new();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Original".to_string(),
            text: "Has VML".to_string(),
        },
    )
    .unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let mut wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    wb2.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "B2".to_string(),
            author: "New".to_string(),
            text: "Also has VML".to_string(),
        },
    )
    .unwrap();
    let saved = wb2.save_to_buffer().unwrap();

    // Verify VML part is present and references both cells.
    let reader = std::io::Cursor::new(&saved);
    let mut archive = zip::ZipArchive::new(reader).unwrap();
    assert!(archive.by_name("xl/drawings/vmlDrawing1.vml").is_ok());

    // Verify both comments survive a full open.
    let mut wb3 = Workbook::open_from_buffer(&saved).unwrap();
    let comments = wb3.get_comments("Sheet1").unwrap();
    assert_eq!(comments.len(), 2);
}

#[test]
fn test_lazy_sparse_comment_paths_remain_package_consistent_after_mutation() {
    use crate::workbook::aux::AuxCategory;

    let mut workbook = Workbook::new();
    workbook.new_sheet("Sheet2").unwrap();
    for (sheet, cell) in [("Sheet1", "A1"), ("Sheet2", "B2")] {
        workbook
            .add_comment(
                sheet,
                &crate::comment::CommentConfig {
                    cell: cell.to_string(),
                    author: "Author".to_string(),
                    text: format!("Comment on {sheet}"),
                },
            )
            .unwrap();
    }
    let options = OpenOptions::new().read_mode(ReadMode::Lazy);
    let base = workbook.save_to_buffer().unwrap();
    let mut sparse = Workbook::open_from_buffer_with_options(&base, &options).unwrap();

    for (sheet_idx, old_number, new_number) in [(0, 1, 7), (1, 2, 9)] {
        let sheet_path = sparse.sheet_part_path(sheet_idx);
        for (category, old_path, new_path) in [
            (
                AuxCategory::Comments,
                format!("xl/comments{old_number}.xml"),
                format!("xl/comments{new_number}.xml"),
            ),
            (
                AuxCategory::Vml,
                format!("xl/drawings/vmlDrawing{old_number}.vml"),
                format!("xl/drawings/vmlDrawing{new_number}.vml"),
            ),
        ] {
            let bytes = sparse
                .deferred_parts
                .remove_path(category, &old_path)
                .unwrap();
            assert!(sparse.deferred_parts.insert(new_path.clone(), bytes));
            for entry in &mut sparse.content_types.overrides {
                if entry.part_name == format!("/{old_path}") {
                    entry.part_name = format!("/{new_path}");
                }
            }
            for relationship in &mut sparse
                .worksheet_rels
                .get_mut(&sheet_idx)
                .unwrap()
                .relationships
            {
                if resolve_relationship_target(&sheet_path, &relationship.target) == old_path {
                    relationship.target = relative_relationship_target(&sheet_path, &new_path);
                }
            }
        }
    }
    let sparse_package = sparse.save_to_buffer().unwrap();
    let mut opened = Workbook::open_from_buffer_with_options(&sparse_package, &options).unwrap();
    opened
        .add_comment(
            "Sheet1",
            &crate::comment::CommentConfig {
                cell: "C3".to_string(),
                author: "Author".to_string(),
                text: "Added comment".to_string(),
            },
        )
        .unwrap();

    let saved = opened.save_to_buffer().unwrap();
    assert_all_package_targets_exist(&saved);
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(&saved)).unwrap();
    for path in [
        "xl/comments7.xml",
        "xl/comments9.xml",
        "xl/drawings/vmlDrawing7.vml",
        "xl/drawings/vmlDrawing9.vml",
    ] {
        assert!(
            archive.by_name(path).is_ok(),
            "missing retained part: {path}"
        );
    }
}

#[test]
fn test_readfast_set_doc_props_then_save_no_duplicate() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", CellValue::Number(1.0))
        .unwrap();
    wb.set_doc_props(crate::doc_props::DocProperties {
        title: Some("Original Title".to_string()),
        ..Default::default()
    });
    let buf = wb.save_to_buffer().unwrap();

    // Open in Lazy mode, update doc props, and save.
    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let mut wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    wb2.set_doc_props(crate::doc_props::DocProperties {
        title: Some("Updated Title".to_string()),
        ..Default::default()
    });
    // This must not fail with a duplicate ZIP entry error.
    let saved = wb2.save_to_buffer().unwrap();

    // Re-open and verify the updated doc props.
    let wb3 = Workbook::open_from_buffer(&saved).unwrap();
    let props = wb3.get_doc_props();
    assert_eq!(props.title, Some("Updated Title".to_string()));
}

#[test]
fn test_read_xml_part_from_reader_worksheet() {
    use sheetkit_xml::worksheet::WorksheetXml;
    let ws_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1"><c r="A1" t="s"><v>0</v></c></row>
    <row r="2"><c r="A2"><v>42</v></c></row>
  </sheetData>
</worksheet>"#;
    let mut buf = Vec::new();
    {
        let cursor = std::io::Cursor::new(&mut buf);
        let mut zip = zip::ZipWriter::new(cursor);
        let opts = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
        zip.start_file("test.xml", opts).unwrap();
        use std::io::Write;
        zip.write_all(ws_xml.as_bytes()).unwrap();
        zip.finish().unwrap();
    }
    let cursor = std::io::Cursor::new(&buf);
    let mut archive = zip::ZipArchive::new(cursor).unwrap();
    let ws: WorksheetXml = read_xml_part(&mut archive, "test.xml").unwrap();
    assert_eq!(ws.sheet_data.rows.len(), 2);
    assert_eq!(ws.sheet_data.rows[0].r, 1);
    assert_eq!(ws.sheet_data.rows[0].cells[0].r, "A1");
    assert_eq!(ws.sheet_data.rows[1].r, 2);
    assert_eq!(ws.sheet_data.rows[1].cells[0].v, Some("42".to_string()));
}

#[test]
fn test_read_xml_part_from_reader_sst() {
    use sheetkit_xml::shared_strings::Sst;
    let sst_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="2">
  <si><t>Hello</t></si>
  <si><t>World</t></si>
</sst>"#;
    let mut buf = Vec::new();
    {
        let cursor = std::io::Cursor::new(&mut buf);
        let mut zip = zip::ZipWriter::new(cursor);
        let opts = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
        zip.start_file("sst.xml", opts).unwrap();
        use std::io::Write;
        zip.write_all(sst_xml.as_bytes()).unwrap();
        zip.finish().unwrap();
    }
    let cursor = std::io::Cursor::new(&buf);
    let mut archive = zip::ZipArchive::new(cursor).unwrap();
    let sst: Sst = read_xml_part(&mut archive, "sst.xml").unwrap();
    assert_eq!(sst.count, Some(2));
    assert_eq!(sst.unique_count, Some(2));
    assert_eq!(sst.items.len(), 2);
    assert_eq!(sst.items[0].t.as_ref().unwrap().value, "Hello");
    assert_eq!(sst.items[1].t.as_ref().unwrap().value, "World");
}

#[test]
fn test_read_xml_part_from_reader_large_worksheet() {
    use sheetkit_xml::worksheet::WorksheetXml;
    let mut ws_xml = String::from(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>"#,
    );
    for i in 1..=500 {
        ws_xml.push_str(&format!(
            "<row r=\"{i}\"><c r=\"A{i}\"><v>{}</v></c><c r=\"B{i}\"><v>{}</v></c></row>",
            i * 10,
            i * 20,
        ));
    }
    ws_xml.push_str("</sheetData></worksheet>");

    let mut buf = Vec::new();
    {
        let cursor = std::io::Cursor::new(&mut buf);
        let mut zip = zip::ZipWriter::new(cursor);
        let opts = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
        zip.start_file("sheet.xml", opts).unwrap();
        use std::io::Write;
        zip.write_all(ws_xml.as_bytes()).unwrap();
        zip.finish().unwrap();
    }
    let cursor = std::io::Cursor::new(&buf);
    let mut archive = zip::ZipArchive::new(cursor).unwrap();
    let ws: WorksheetXml = read_xml_part(&mut archive, "sheet.xml").unwrap();
    assert_eq!(ws.sheet_data.rows.len(), 500);
    assert_eq!(ws.sheet_data.rows[0].r, 1);
    assert_eq!(ws.sheet_data.rows[0].cells[0].v, Some("10".to_string()));
    assert_eq!(ws.sheet_data.rows[499].r, 500);
    assert_eq!(
        ws.sheet_data.rows[499].cells[1].v,
        Some("10000".to_string())
    );
}

// -- Copy-on-write passthrough tests --

#[test]
fn test_lazy_open_save_without_modification_roundtrips() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "Hello").unwrap();
    wb.set_cell_value("Sheet1", "B1", 42.0f64).unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = crate::workbook::open_options::OpenOptions::new()
        .read_mode(crate::workbook::open_options::ReadMode::Lazy);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();

    // No modifications: save should use passthrough for the worksheet.
    let saved = wb2.save_to_buffer().unwrap();

    // Re-open in Eager mode and verify data integrity.
    let wb3 = Workbook::open_from_buffer(&saved).unwrap();
    assert_eq!(
        wb3.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("Hello".to_string())
    );
    assert_eq!(
        wb3.get_cell_value("Sheet1", "B1").unwrap(),
        CellValue::Number(42.0)
    );
}

#[test]
fn test_lazy_open_modify_one_sheet_passthroughs_others() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "First sheet").unwrap();
    wb.new_sheet("Sheet2").unwrap();
    wb.set_cell_value("Sheet2", "A1", "Second sheet").unwrap();
    wb.new_sheet("Sheet3").unwrap();
    wb.set_cell_value("Sheet3", "A1", "Third sheet").unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = crate::workbook::open_options::OpenOptions::new()
        .read_mode(crate::workbook::open_options::ReadMode::Lazy);
    let mut wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();

    // Only modify Sheet2; Sheet1 and Sheet3 should use passthrough.
    wb2.set_cell_value("Sheet2", "B1", "Modified").unwrap();

    // Verify dirty tracking.
    assert!(!wb2.is_sheet_dirty(0), "Sheet1 should not be dirty");
    assert!(wb2.is_sheet_dirty(1), "Sheet2 should be dirty");
    assert!(!wb2.is_sheet_dirty(2), "Sheet3 should not be dirty");

    let saved = wb2.save_to_buffer().unwrap();

    let wb3 = Workbook::open_from_buffer(&saved).unwrap();
    assert_eq!(
        wb3.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("First sheet".to_string())
    );
    assert_eq!(
        wb3.get_cell_value("Sheet2", "A1").unwrap(),
        CellValue::String("Second sheet".to_string())
    );
    assert_eq!(
        wb3.get_cell_value("Sheet2", "B1").unwrap(),
        CellValue::String("Modified".to_string())
    );
    assert_eq!(
        wb3.get_cell_value("Sheet3", "A1").unwrap(),
        CellValue::String("Third sheet".to_string())
    );
}

#[test]
fn test_lazy_open_deferred_aux_parts_preserved() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "data").unwrap();
    wb.set_doc_props(crate::doc_props::DocProperties {
        title: Some("Test Title".to_string()),
        creator: Some("Test Author".to_string()),
        ..Default::default()
    });
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Tester".to_string(),
            text: "A comment".to_string(),
        },
    )
    .unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = crate::workbook::open_options::OpenOptions::new()
        .read_mode(crate::workbook::open_options::ReadMode::Lazy);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();

    // Save without touching anything; deferred aux parts should be preserved.
    let saved = wb2.save_to_buffer().unwrap();

    let mut wb3 = Workbook::open_from_buffer(&saved).unwrap();
    assert_eq!(
        wb3.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("data".to_string())
    );
    let props = wb3.get_doc_props();
    assert_eq!(props.title.as_deref(), Some("Test Title"));
    assert_eq!(props.creator.as_deref(), Some("Test Author"));
    let comments = wb3.get_comments("Sheet1").unwrap();
    assert_eq!(comments.len(), 1);
    assert_eq!(comments[0].text, "A comment");
}

#[test]
fn test_eager_open_save_preserves_all_data() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "data").unwrap();
    wb.set_cell_value("Sheet1", "B1", 42.0f64).unwrap();
    wb.new_sheet("Sheet2").unwrap();
    wb.set_cell_value("Sheet2", "A1", "sheet2").unwrap();
    let buf = wb.save_to_buffer().unwrap();

    // Eager mode (default): all sheets parsed at open time.
    let wb2 = Workbook::open_from_buffer(&buf).unwrap();
    let saved = wb2.save_to_buffer().unwrap();

    let wb3 = Workbook::open_from_buffer(&saved).unwrap();
    assert_eq!(
        wb3.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("data".to_string())
    );
    assert_eq!(
        wb3.get_cell_value("Sheet1", "B1").unwrap(),
        CellValue::Number(42.0)
    );
    assert_eq!(
        wb3.get_cell_value("Sheet2", "A1").unwrap(),
        CellValue::String("sheet2".to_string())
    );
}

#[test]
fn test_lazy_read_then_save_passthrough() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "value").unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = crate::workbook::open_options::OpenOptions::new()
        .read_mode(crate::workbook::open_options::ReadMode::Lazy);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();

    // Read the value (triggers hydration via worksheet_ref, not mutation).
    let val = wb2.get_cell_value("Sheet1", "A1").unwrap();
    assert_eq!(val, CellValue::String("value".to_string()));

    // Sheet was read but not modified, so it should NOT be dirty.
    assert!(!wb2.is_sheet_dirty(0));

    // Save should still use passthrough for the untouched sheet.
    let saved = wb2.save_to_buffer().unwrap();
    let wb3 = Workbook::open_from_buffer(&saved).unwrap();
    assert_eq!(
        wb3.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("value".to_string())
    );
}

#[test]
fn test_cow_passthrough_with_styles_and_formulas() {
    let mut wb = Workbook::new();
    let style_id = wb
        .add_style(&crate::style::Style {
            font: Some(crate::style::FontStyle {
                bold: true,
                ..Default::default()
            }),
            ..Default::default()
        })
        .unwrap();
    wb.set_cell_value("Sheet1", "A1", "styled").unwrap();
    wb.set_cell_style("Sheet1", "A1", style_id).unwrap();
    wb.set_cell_formula("Sheet1", "B1", "LEN(A1)").unwrap();
    wb.new_sheet("Sheet2").unwrap();
    wb.set_cell_value("Sheet2", "A1", "other").unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = crate::workbook::open_options::OpenOptions::new()
        .read_mode(crate::workbook::open_options::ReadMode::Lazy);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    let saved = wb2.save_to_buffer().unwrap();

    let wb3 = Workbook::open_from_buffer(&saved).unwrap();
    assert_eq!(
        wb3.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("styled".to_string())
    );
    assert_eq!(wb3.get_cell_style("Sheet1", "A1").unwrap(), Some(style_id));
    match wb3.get_cell_value("Sheet1", "B1").unwrap() {
        CellValue::Formula { expr, .. } => assert_eq!(expr, "LEN(A1)"),
        other => panic!("expected formula, got {:?}", other),
    }
    assert_eq!(
        wb3.get_cell_value("Sheet2", "A1").unwrap(),
        CellValue::String("other".to_string())
    );
}

#[test]
fn test_new_workbook_sheets_are_dirty() {
    let wb = Workbook::new();
    assert!(wb.is_sheet_dirty(0), "new workbook sheet should be dirty");
}

#[test]
fn test_eager_open_sheets_start_clean() {
    use crate::workbook::open_options::{AuxParts, OpenOptions, ReadMode};

    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "test").unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    assert!(
        !wb2.is_sheet_dirty(0),
        "eagerly parsed sheet should retain raw bytes and start clean"
    );
}

#[test]
fn test_lazy_open_sheets_start_clean() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "test").unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = crate::workbook::open_options::OpenOptions::new()
        .read_mode(crate::workbook::open_options::ReadMode::Lazy);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    assert!(
        !wb2.is_sheet_dirty(0),
        "lazily deferred sheet should start clean"
    );
}

#[test]
fn test_lazy_mutation_marks_dirty() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "test").unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = crate::workbook::open_options::OpenOptions::new()
        .read_mode(crate::workbook::open_options::ReadMode::Lazy);
    let mut wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    assert!(!wb2.is_sheet_dirty(0));

    wb2.set_cell_value("Sheet1", "B1", "new").unwrap();
    assert!(
        wb2.is_sheet_dirty(0),
        "sheet should be dirty after mutation"
    );
}

#[test]
fn test_lazy_open_multi_sheet_selective_dirty() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "s1").unwrap();
    wb.new_sheet("Sheet2").unwrap();
    wb.set_cell_value("Sheet2", "A1", "s2").unwrap();
    wb.new_sheet("Sheet3").unwrap();
    wb.set_cell_value("Sheet3", "A1", "s3").unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = crate::workbook::open_options::OpenOptions::new()
        .read_mode(crate::workbook::open_options::ReadMode::Lazy);
    let mut wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();

    // All sheets start clean.
    assert!(!wb2.is_sheet_dirty(0));
    assert!(!wb2.is_sheet_dirty(1));
    assert!(!wb2.is_sheet_dirty(2));

    // Read Sheet1 (no mutation).
    let _ = wb2.get_cell_value("Sheet1", "A1").unwrap();
    assert!(!wb2.is_sheet_dirty(0), "reading should not dirty a sheet");

    // Mutate Sheet3.
    wb2.set_cell_value("Sheet3", "B1", "modified").unwrap();
    assert!(!wb2.is_sheet_dirty(0));
    assert!(!wb2.is_sheet_dirty(1));
    assert!(wb2.is_sheet_dirty(2));

    // Save and verify all data.
    let saved = wb2.save_to_buffer().unwrap();
    let wb3 = Workbook::open_from_buffer(&saved).unwrap();
    assert_eq!(
        wb3.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("s1".to_string())
    );
    assert_eq!(
        wb3.get_cell_value("Sheet2", "A1").unwrap(),
        CellValue::String("s2".to_string())
    );
    assert_eq!(
        wb3.get_cell_value("Sheet3", "A1").unwrap(),
        CellValue::String("s3".to_string())
    );
    assert_eq!(
        wb3.get_cell_value("Sheet3", "B1").unwrap(),
        CellValue::String("modified".to_string())
    );
}

#[test]
fn test_sheets_filter_preserves_filtered_sheet_with_comments_on_save() {
    let mut wb = Workbook::new();
    wb.new_sheet("Sheet2").unwrap();
    wb.set_cell_value("Sheet1", "A1", CellValue::String("keep_me".to_string()))
        .unwrap();
    wb.set_cell_value("Sheet2", "A1", CellValue::String("s2".to_string()))
        .unwrap();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Test".to_string(),
            text: "a comment".to_string(),
        },
    )
    .unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().sheets(vec!["Sheet2".to_string()]);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    assert_eq!(
        wb2.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::Empty
    );

    let buf2 = wb2.save_to_buffer().unwrap();
    let opts_all = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let wb3 = Workbook::open_from_buffer_with_options(&buf2, &opts_all).unwrap();
    assert_eq!(
        wb3.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("keep_me".to_string()),
    );
    assert_eq!(
        wb3.get_cell_value("Sheet2", "A1").unwrap(),
        CellValue::String("s2".to_string()),
    );
}

#[test]
fn eager_open_preserves_clean_graph_xml() {
    let (input, chart, drawing, drawing_rels) = opaque_graph_buffer();
    let options = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let mut workbook = Workbook::open_from_buffer_with_options(&input, &options).unwrap();

    assert_eq!(workbook.raw_charts.len(), 1);
    assert!(!workbook
        .raw_graph_parts
        .contains_key("xl/charts/chart1.xml"));
    assert_eq!(
        workbook.drawings.len(),
        1,
        "drawing must parse successfully"
    );
    workbook
        .set_cell_value("Sheet1", "A20", "unrelated edit")
        .unwrap();
    assert!(workbook.dirty_graph_parts.is_empty());

    let saved = workbook.save_to_buffer().unwrap();
    assert_eq!(zip_part(&saved, "xl/charts/chart1.xml"), chart);
    assert_eq!(zip_part(&saved, "xl/drawings/drawing1.xml"), drawing);
    assert_eq!(
        zip_part(&saved, "xl/drawings/_rels/drawing1.xml.rels"),
        drawing_rels
    );
}

#[test]
fn clean_typed_chart_owner_prefers_its_raw_original() {
    let base = workbook_with_chart_buffer();
    let raw_chart = zip_part(&base, "xl/charts/chart1.xml")
        .into_iter()
        .chain(b"\n".iter().copied())
        .collect::<Vec<_>>();
    let mut workbook = Workbook::new();
    use crate::chart::{ChartConfig, ChartSeries, ChartType};
    workbook
        .add_chart(
            "Sheet1",
            "E2",
            "L15",
            &ChartConfig {
                chart_type: ChartType::Col,
                title: None,
                series: vec![ChartSeries {
                    name: "Values".to_string(),
                    categories: "Sheet1!$A$1:$A$3".to_string(),
                    values: "Sheet1!$B$1:$B$3".to_string(),
                    x_values: None,
                    bubble_sizes: None,
                }],
                show_legend: false,
                view_3d: None,
            },
        )
        .unwrap();
    workbook.remember_raw_graph_part("xl/charts/chart1.xml".to_string(), raw_chart.clone());
    workbook.dirty_graph_parts.remove("xl/charts/chart1.xml");

    let saved = workbook.save_to_buffer().unwrap();
    assert_eq!(zip_part(&saved, "xl/charts/chart1.xml"), raw_chart);
}

#[test]
fn raw_graph_paths_are_reserved_for_part_allocation() {
    let mut workbook = Workbook::new();
    workbook.remember_raw_graph_part("xl/charts/chart1.xml".to_string(), b"chart".to_vec());
    workbook.remember_raw_graph_part("xl/drawings/drawing1.xml".to_string(), b"drawing".to_vec());

    assert_eq!(
        workbook.next_available_part_path("xl/charts/chart", ".xml"),
        "xl/charts/chart2.xml"
    );
    assert_eq!(
        workbook.next_available_part_path("xl/drawings/drawing", ".xml"),
        "xl/drawings/drawing2.xml"
    );
}

#[test]
fn lazy_hydration_is_read_only_for_graph_parts() {
    let (input, chart, drawing, drawing_rels) = opaque_graph_buffer();
    let options = OpenOptions::new().read_mode(ReadMode::Lazy);
    let mut workbook = Workbook::open_from_buffer_with_options(&input, &options).unwrap();

    workbook.hydrate_drawings();
    assert_eq!(workbook.raw_charts.len(), 1);
    assert!(!workbook
        .raw_graph_parts
        .contains_key("xl/charts/chart1.xml"));
    assert_eq!(
        workbook.drawings.len(),
        1,
        "drawing must hydrate successfully"
    );
    assert!(workbook.dirty_graph_parts.is_empty());

    let saved = workbook.save_to_buffer().unwrap();
    assert_eq!(zip_part(&saved, "xl/charts/chart1.xml"), chart);
    assert_eq!(zip_part(&saved, "xl/drawings/drawing1.xml"), drawing);
    assert_eq!(
        zip_part(&saved, "xl/drawings/_rels/drawing1.xml.rels"),
        drawing_rels
    );
}

#[test]
fn eager_open_preserves_parse_failed_drawing_and_relationships() {
    let base = workbook_with_chart_buffer();
    let drawing = b"<xdr:wsDr><broken></xdr:wsDr>".to_vec();
    let drawing_rels = b"<Relationships><broken></Relationships>".to_vec();
    let input = rewrite_zip_parts(
        &base,
        &[
            ("xl/drawings/drawing1.xml", Some(drawing.clone())),
            (
                "xl/drawings/_rels/drawing1.xml.rels",
                Some(drawing_rels.clone()),
            ),
        ],
    );

    let options = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let mut workbook = Workbook::open_from_buffer_with_options(&input, &options).unwrap();
    workbook
        .set_cell_value("Sheet1", "A20", "unrelated edit")
        .unwrap();
    let saved = workbook.save_to_buffer().unwrap();

    assert_eq!(zip_part(&saved, "xl/drawings/drawing1.xml"), drawing);
    assert_eq!(
        zip_part(&saved, "xl/drawings/_rels/drawing1.xml.rels"),
        drawing_rels
    );
}

#[test]
fn eager_open_preserves_unsupported_chart_and_drawing_nodes() {
    let (input, chart, drawing) = unsupported_graph_buffer();
    let options = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let mut workbook = Workbook::open_from_buffer_with_options(&input, &options).unwrap();

    workbook
        .set_cell_value("Sheet1", "A20", "unrelated edit")
        .unwrap();
    let saved = workbook.save_to_buffer().unwrap();

    assert_eq!(zip_part(&saved, "xl/charts/chart1.xml"), chart);
    assert_eq!(zip_part(&saved, "xl/drawings/drawing1.xml"), drawing);
}

#[test]
fn mutating_drawing_keeps_existing_chart_raw_xml_clean() {
    use crate::chart::{ChartConfig, ChartSeries, ChartType};

    let (input, chart, drawing, _) = opaque_graph_buffer();
    let options = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let mut workbook = Workbook::open_from_buffer_with_options(&input, &options).unwrap();
    workbook
        .add_chart(
            "Sheet1",
            "E20",
            "L30",
            &ChartConfig {
                chart_type: ChartType::Line,
                title: None,
                series: vec![ChartSeries {
                    name: "New values".to_string(),
                    categories: "Sheet1!$A$1:$A$3".to_string(),
                    values: "Sheet1!$C$1:$C$3".to_string(),
                    x_values: None,
                    bubble_sizes: None,
                }],
                show_legend: false,
                view_3d: None,
            },
        )
        .unwrap();
    assert!(!workbook.dirty_graph_parts.contains("xl/charts/chart1.xml"));
    assert!(workbook.dirty_graph_parts.contains("xl/charts/chart2.xml"));
    assert!(workbook
        .dirty_graph_parts
        .contains("xl/drawings/drawing1.xml"));
    assert!(workbook
        .dirty_graph_parts
        .contains("xl/drawings/_rels/drawing1.xml.rels"));

    let saved = workbook.save_to_buffer().unwrap();
    assert_eq!(zip_part(&saved, "xl/charts/chart1.xml"), chart);
    assert_ne!(zip_part(&saved, "xl/drawings/drawing1.xml"), drawing);
    assert!(zip_entry_count(&saved, "xl/charts/chart2.xml") == 1);
}

#[test]
fn graph_relationship_mutations_reject_unparseable_raw_rels_atomically() {
    use crate::chart::{ChartConfig, ChartSeries, ChartType};
    use crate::image::{ImageConfig, ImageFormat};

    let base = workbook_with_chart_buffer();
    let input = rewrite_zip_parts(
        &base,
        &[(
            "xl/drawings/_rels/drawing1.xml.rels",
            Some(b"<Relationships><opaque></Relationships>".to_vec()),
        )],
    );
    let options = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let mut workbook = Workbook::open_from_buffer_with_options(&input, &options).unwrap();
    assert_eq!(workbook.drawings.len(), 1);
    assert!(!workbook.drawing_rels.contains_key(&0));
    let before = workbook.save_to_buffer().unwrap();

    let chart_error = workbook
        .add_chart(
            "Sheet1",
            "E20",
            "L30",
            &ChartConfig {
                chart_type: ChartType::Line,
                title: None,
                series: vec![ChartSeries {
                    name: "New values".to_string(),
                    categories: "Sheet1!$A$1:$A$3".to_string(),
                    values: "Sheet1!$C$1:$C$3".to_string(),
                    x_values: None,
                    bubble_sizes: None,
                }],
                show_legend: false,
                view_3d: None,
            },
        )
        .unwrap_err();
    assert!(matches!(chart_error, Error::InvalidArgument(_)));
    assert_eq!(workbook.save_to_buffer().unwrap(), before);

    let image_error = workbook
        .add_image(
            "Sheet1",
            &ImageConfig {
                data: vec![0x89, 0x50, 0x4e, 0x47],
                format: ImageFormat::Png,
                from_cell: "A20".to_string(),
                width_px: 10,
                height_px: 10,
            },
        )
        .unwrap_err();
    assert!(matches!(image_error, Error::InvalidArgument(_)));
    assert_eq!(workbook.save_to_buffer().unwrap(), before);
}

#[test]
fn delete_sheet_rejects_owned_unparseable_raw_drawing_atomically() {
    let base = workbook_with_chart_buffer();
    let opaque_drawing = b"<xdr:wsDr><opaque></xdr:wsDr>".to_vec();
    let input = rewrite_zip_parts(
        &base,
        &[("xl/drawings/drawing1.xml", Some(opaque_drawing.clone()))],
    );
    let options = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let mut workbook = Workbook::open_from_buffer_with_options(&input, &options).unwrap();
    assert!(!workbook.worksheet_drawings.contains_key(&0));
    let before = workbook.save_to_buffer().unwrap();

    let error = workbook.delete_sheet("Sheet1").unwrap_err();
    assert!(matches!(error, Error::InvalidArgument(_)));
    assert_eq!(workbook.sheet_names(), vec!["Sheet1", "Sheet2"]);
    let after = workbook.save_to_buffer().unwrap();
    assert_eq!(after, before);
    assert_eq!(zip_part(&after, "xl/drawings/drawing1.xml"), opaque_drawing);
    assert_eq!(zip_entry_count(&after, "xl/drawings/drawing1.xml"), 1);
}

#[test]
fn eager_edit_preserves_untouched_worksheet_bytes_with_extensions() {
    let mut workbook = Workbook::new();
    workbook.new_sheet("Untouched").unwrap();
    let base = workbook.save_to_buffer().unwrap();
    let sheet_path = "xl/worksheets/sheet2.xml";
    let raw_sheet = String::from_utf8(zip_part(&base, sheet_path)).unwrap();
    let raw_sheet = raw_sheet.replacen(
        "</worksheet>",
        concat!(
            "<colBreaks count=\"1\" manualBreakCount=\"1\">",
            "<brk id=\"3\" min=\"0\" max=\"1048575\" man=\"true\"/>",
            "</colBreaks>",
            "<extLst><ext uri=\"{opaque-sheet-extension}\">",
            "<opaque:payload xmlns:opaque=\"urn:sheetkit:test\" value=\"keep\"/>",
            "</ext></extLst></worksheet>"
        ),
        1,
    );
    let raw_sheet = raw_sheet.into_bytes();
    let input = rewrite_zip_parts(&base, &[(sheet_path, Some(raw_sheet.clone()))]);
    let options = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let mut opened = Workbook::open_from_buffer_with_options(&input, &options).unwrap();

    assert!(!opened.is_sheet_dirty(0));
    assert!(!opened.is_sheet_dirty(1));
    opened.set_cell_value("Sheet1", "A1", "changed").unwrap();
    let saved = opened.save_to_buffer().unwrap();

    assert_eq!(zip_part(&saved, sheet_path), raw_sheet);
    assert_eq!(zip_entry_count(&saved, sheet_path), 1);
    let saved_sheet = String::from_utf8(zip_part(&saved, sheet_path)).unwrap();
    assert_eq!(saved_sheet.matches("<extLst>").count(), 1);
}

#[test]
fn eager_sparkline_removal_does_not_reuse_stale_raw_sheet_xml() {
    let mut workbook = Workbook::new();
    workbook
        .add_sparkline(
            "Sheet1",
            &crate::sparkline::SparklineConfig::new("Sheet1!A1:A3", "B1"),
        )
        .unwrap();
    let base = workbook.save_to_buffer().unwrap();
    assert!(
        String::from_utf8(zip_part(&base, "xl/worksheets/sheet1.xml"))
            .unwrap()
            .contains("sparklineGroups")
    );

    let options = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let mut opened = Workbook::open_from_buffer_with_options(&base, &options).unwrap();
    opened.remove_sparkline("Sheet1", "B1").unwrap();
    let saved = opened.save_to_buffer().unwrap();
    let saved_sheet = String::from_utf8(zip_part(&saved, "xl/worksheets/sheet1.xml")).unwrap();

    assert!(!saved_sheet.contains("sparklineGroups"));
    assert!(!saved_sheet.contains("<extLst>"));
    assert_eq!(zip_entry_count(&saved, "xl/worksheets/sheet1.xml"), 1);
}

#[test]
fn lazy_sparkline_addition_bypasses_clean_package_raw_copy() {
    let base = Workbook::new().save_to_buffer().unwrap();
    let mut opened = Workbook::open_from_buffer_with_options(
        &base,
        &OpenOptions::new().read_mode(ReadMode::Lazy),
    )
    .unwrap();
    opened
        .add_sparkline(
            "Sheet1",
            &crate::sparkline::SparklineConfig::new("Sheet1!A1:A3", "B1"),
        )
        .unwrap();
    opened
        .add_sparkline(
            "Sheet1",
            &crate::sparkline::SparklineConfig::new("Sheet1!C1:C3", "D1"),
        )
        .unwrap();

    let saved = opened.save_to_buffer().unwrap();
    let reopened = Workbook::open_from_buffer_with_options(
        &saved,
        &OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .aux_parts(AuxParts::EagerLoad),
    )
    .unwrap();
    assert_eq!(reopened.get_sparklines("Sheet1").unwrap().len(), 2);
}

#[test]
fn dirty_sheet_extras_follow_worksheet_schema_order() {
    let mut workbook = Workbook::new();
    workbook
        .add_table(
            "Sheet1",
            &crate::table::TableConfig {
                name: "Table1".to_string(),
                display_name: "Table1".to_string(),
                range: "A1:B3".to_string(),
                columns: vec![
                    crate::table::TableColumn {
                        name: "Name".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                    crate::table::TableColumn {
                        name: "Value".to_string(),
                        totals_row_function: None,
                        totals_row_label: None,
                    },
                ],
                ..crate::table::TableConfig::default()
            },
        )
        .unwrap();
    workbook
        .add_comment(
            "Sheet1",
            &crate::comment::CommentConfig {
                cell: "A1".to_string(),
                author: "Author".to_string(),
                text: "Comment".to_string(),
            },
        )
        .unwrap();
    workbook
        .add_sparkline(
            "Sheet1",
            &crate::sparkline::SparklineConfig::new("Sheet1!B1:B3", "C1"),
        )
        .unwrap();

    let saved = workbook.save_to_buffer().unwrap();
    let sheet = String::from_utf8(zip_part(&saved, "xl/worksheets/sheet1.xml")).unwrap();
    let legacy = sheet.find("<legacyDrawing ").unwrap();
    let tables = sheet.find("<tableParts ").unwrap();
    let extensions = sheet.find("<extLst>").unwrap();
    let closing = sheet.rfind("</worksheet>").unwrap();

    assert!(legacy < tables, "legacyDrawing must precede tableParts");
    assert!(tables < extensions, "tableParts must precede extLst");
    assert!(
        extensions < closing,
        "extLst must be the final worksheet child"
    );
}

#[test]
fn workbook_xml_uses_raw_bytes_until_its_typed_owner_changes() {
    let base = Workbook::new().save_to_buffer().unwrap();
    let raw_workbook = String::from_utf8(zip_part(&base, "xl/workbook.xml")).unwrap();
    let raw_workbook = raw_workbook
        .replacen(
            "<workbookPr",
            concat!(
                "<fileSharing readOnlyRecommended=\"true\" userName=\"owner\"/>",
                "<workbookPr"
            ),
            1,
        )
        .replacen(
            "</sheets>",
            concat!(
                "</sheets><externalReferences>",
                "<externalReference r:id=\"rIdExternal\"/>",
                "</externalReferences>"
            ),
            1,
        )
        .replacen(
            "</workbook>",
            concat!(
                "<oleSize ref=\"A1:C3\"/>",
                "<extLst><ext uri=\"{opaque-workbook-extension}\">",
                "<opaque:payload xmlns:opaque=\"urn:sheetkit:test\" value=\"keep\"/>",
                "</ext></extLst></workbook>"
            ),
            1,
        );
    assert!(raw_workbook.contains("fileSharing"));
    let raw_workbook = raw_workbook.into_bytes();
    let input = rewrite_zip_parts(&base, &[("xl/workbook.xml", Some(raw_workbook.clone()))]);
    let options = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);

    let mut cell_edit = Workbook::open_from_buffer_with_options(&input, &options).unwrap();
    assert_eq!(
        cell_edit
            .workbook_xml
            .file_sharing
            .as_ref()
            .and_then(|sharing| sharing.user_name.as_deref()),
        Some("owner")
    );
    assert_eq!(
        cell_edit
            .workbook_xml
            .ole_size
            .as_ref()
            .map(|size| size.reference.as_str()),
        Some("A1:C3")
    );
    assert_eq!(
        cell_edit
            .workbook_xml
            .external_references
            .as_ref()
            .and_then(|references| references.references.first())
            .map(|reference| reference.r_id.as_str()),
        Some("rIdExternal")
    );
    cell_edit.set_cell_value("Sheet1", "A1", "changed").unwrap();
    let cell_saved = cell_edit.save_to_buffer().unwrap();
    assert_eq!(zip_part(&cell_saved, "xl/workbook.xml"), raw_workbook);
    assert_eq!(zip_entry_count(&cell_saved, "xl/workbook.xml"), 1);

    let mut owner_edit = Workbook::open_from_buffer_with_options(&input, &options).unwrap();
    owner_edit.new_sheet("Added").unwrap();
    let owner_saved = owner_edit.save_to_buffer().unwrap();
    let owner_xml = zip_part(&owner_saved, "xl/workbook.xml");
    assert_ne!(owner_xml, raw_workbook);
    let owner_xml = String::from_utf8(owner_xml).unwrap();
    assert!(owner_xml.contains("name=\"Added\""));
    assert!(owner_xml.contains("r:id=\"rIdExternal\""));
    assert_eq!(zip_entry_count(&owner_saved, "xl/workbook.xml"), 1);
}

fn opaque_doc_props_buffer() -> (Vec<u8>, Vec<u8>, Vec<u8>, Vec<u8>) {
    let mut workbook = Workbook::new();
    workbook.set_doc_props(crate::doc_props::DocProperties {
        title: Some("Original".to_string()),
        ..Default::default()
    });
    workbook.set_app_props(crate::doc_props::AppProperties {
        application: Some("Original app".to_string()),
        ..Default::default()
    });
    workbook.set_custom_property(
        "Original",
        crate::doc_props::CustomPropertyValue::String("value".to_string()),
    );
    let base = workbook.save_to_buffer().unwrap();
    let core = b"<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\"><broken></cp:coreProperties>".to_vec();
    let app = b"<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\"><broken></Properties>".to_vec();
    let custom = concat!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>",
        "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties\" ",
        "xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\">",
        "<property fmtid=\"{D5CDD505-2E9C-101B-9397-08002B2CF9AE}\" pid=\"2\" name=\"Empty\">",
        "<vt:empty/></property></Properties>"
    )
    .as_bytes()
    .to_vec();
    let input = rewrite_zip_parts(
        &base,
        &[
            ("docProps/core.xml", Some(core.clone())),
            ("docProps/app.xml", Some(app.clone())),
            ("docProps/custom.xml", Some(custom.clone())),
        ],
    );
    (input, core, app, custom)
}

fn doc_props_options(read_mode: ReadMode) -> OpenOptions {
    let options = OpenOptions::new().read_mode(read_mode);
    if read_mode == ReadMode::Eager {
        options.aux_parts(AuxParts::EagerLoad)
    } else {
        options
    }
}

#[test]
fn eager_and_lazy_noop_preserve_each_opaque_doc_props_part() {
    let (input, core, app, custom) = opaque_doc_props_buffer();
    for read_mode in [ReadMode::Eager, ReadMode::Lazy] {
        let opened =
            Workbook::open_from_buffer_with_options(&input, &doc_props_options(read_mode)).unwrap();
        let saved = opened.save_to_buffer().unwrap();

        for (path, expected) in [
            ("docProps/core.xml", core.as_slice()),
            ("docProps/app.xml", app.as_slice()),
            ("docProps/custom.xml", custom.as_slice()),
        ] {
            assert_eq!(zip_part(&saved, path), expected, "{read_mode:?}: {path}");
            assert_eq!(zip_entry_count(&saved, path), 1, "{read_mode:?}: {path}");
        }
    }
}

#[test]
fn eager_and_lazy_doc_props_mutations_only_rewrite_the_target_part() {
    let (input, core, app, custom) = opaque_doc_props_buffer();
    for read_mode in [ReadMode::Eager, ReadMode::Lazy] {
        let options = doc_props_options(read_mode);

        let mut core_edit = Workbook::open_from_buffer_with_options(&input, &options).unwrap();
        core_edit.set_doc_props(crate::doc_props::DocProperties {
            title: Some("Updated".to_string()),
            ..Default::default()
        });
        let saved = core_edit.save_to_buffer().unwrap();
        assert_ne!(zip_part(&saved, "docProps/core.xml"), core);
        assert_eq!(zip_part(&saved, "docProps/app.xml"), app);
        assert_eq!(zip_part(&saved, "docProps/custom.xml"), custom);

        let mut app_edit = Workbook::open_from_buffer_with_options(&input, &options).unwrap();
        app_edit.set_app_props(crate::doc_props::AppProperties {
            application: Some("Updated app".to_string()),
            ..Default::default()
        });
        let saved = app_edit.save_to_buffer().unwrap();
        assert_eq!(zip_part(&saved, "docProps/core.xml"), core);
        assert_ne!(zip_part(&saved, "docProps/app.xml"), app);
        assert_eq!(zip_part(&saved, "docProps/custom.xml"), custom);

        let mut custom_edit = Workbook::open_from_buffer_with_options(&input, &options).unwrap();
        custom_edit
            .set_custom_property("Updated", crate::doc_props::CustomPropertyValue::Bool(true));
        let saved = custom_edit.save_to_buffer().unwrap();
        assert_eq!(zip_part(&saved, "docProps/core.xml"), core);
        assert_eq!(zip_part(&saved, "docProps/app.xml"), app);
        assert_ne!(zip_part(&saved, "docProps/custom.xml"), custom);
        for path in [
            "docProps/core.xml",
            "docProps/app.xml",
            "docProps/custom.xml",
        ] {
            assert_eq!(zip_entry_count(&saved, path), 1, "{read_mode:?}: {path}");
        }
    }
}

#[test]
fn lazy_pivot_hydration_leaves_cache_records_unparsed() {
    use crate::pivot::{AggregateFunction, PivotDataField, PivotField, PivotTableConfig};
    use crate::workbook::aux::AuxCategory;

    let mut workbook = Workbook::new();
    for (cell, value) in [("A1", "Region"), ("B1", "Sales"), ("A2", "North")] {
        workbook.set_cell_value("Sheet1", cell, value).unwrap();
    }
    workbook.set_cell_value("Sheet1", "B2", 100.0).unwrap();
    workbook
        .add_pivot_table(&PivotTableConfig {
            name: "Pivot".to_string(),
            source_sheet: "Sheet1".to_string(),
            source_range: "A1:B2".to_string(),
            target_sheet: "Sheet1".to_string(),
            target_cell: "E1".to_string(),
            rows: vec![PivotField {
                name: "Region".to_string(),
            }],
            columns: vec![],
            data: vec![PivotDataField {
                name: "Sales".to_string(),
                function: AggregateFunction::Sum,
                display_name: None,
            }],
        })
        .unwrap();
    let package = workbook.save_to_buffer().unwrap();

    let mut lazy = Workbook::open_from_buffer(&package).unwrap();
    lazy.hydrate_pivot_tables();
    assert_eq!(lazy.pivot_tables.len(), 1);
    assert_eq!(lazy.pivot_cache_defs.len(), 1);
    assert!(lazy.pivot_cache_records.is_empty());
    assert!(lazy
        .deferred_parts
        .get_path(
            AuxCategory::PivotCaches,
            "xl/pivotCache/pivotCacheRecords1.xml"
        )
        .is_some());
}
