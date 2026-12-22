use super::*;
use crate::chart::{ChartSeries, ChartType};
use crate::image::ImageFormat;
use crate::workbook::aux::AuxCategory;
use sheetkit_xml::worksheet_capture::{OpaqueChild, WorksheetSlot};
use std::io::Read;
use tempfile::TempDir;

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

fn assert_package_integrity(bytes: &[u8]) {
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
    let names: Vec<String> = (0..archive.len())
        .map(|index| archive.by_index(index).unwrap().name().to_string())
        .collect();
    let unique_names: std::collections::HashSet<&str> = names.iter().map(String::as_str).collect();
    assert_eq!(names.len(), unique_names.len(), "duplicate ZIP entry");

    let mut content_types_xml = String::new();
    archive
        .by_name("[Content_Types].xml")
        .unwrap()
        .read_to_string(&mut content_types_xml)
        .unwrap();
    let content_types: ContentTypes = super::io::xml_from_str(&content_types_xml).unwrap();
    let mut part_names = std::collections::HashSet::new();
    for entry in content_types.overrides {
        assert!(part_names.insert(entry.part_name.clone()));
        let is_unset_document_property = matches!(
            entry.part_name.as_str(),
            "/docProps/core.xml" | "/docProps/app.xml" | "/docProps/custom.xml"
        ) && !unique_names
            .contains(entry.part_name.trim_start_matches('/'));
        if is_unset_document_property {
            continue;
        }
        assert!(
            unique_names.contains(entry.part_name.trim_start_matches('/')),
            "content type target missing: {}",
            entry.part_name
        );
    }

    let rel_paths: Vec<String> = names
        .iter()
        .filter(|name| name.ends_with(".rels"))
        .cloned()
        .collect();
    for rel_path in rel_paths {
        let mut xml = String::new();
        archive
            .by_name(&rel_path)
            .unwrap()
            .read_to_string(&mut xml)
            .unwrap();
        let relationships: Relationships = super::io::xml_from_str(&xml).unwrap();
        let owner = if rel_path == "_rels/.rels" {
            String::new()
        } else {
            let (dir, file) = rel_path.rsplit_once("/_rels/").unwrap();
            format!("{dir}/{}", file.trim_end_matches(".rels"))
        };
        for relationship in relationships.relationships {
            if relationship.target_mode.as_deref() == Some("External") {
                continue;
            }
            let target =
                crate::workbook_paths::resolve_relationship_target(&owner, &relationship.target);
            let is_unset_document_property = rel_path == "_rels/.rels"
                && matches!(
                    relationship.rel_type.as_str(),
                    rel_types::CORE_PROPERTIES
                        | rel_types::EXTENDED_PROPERTIES
                        | rel_types::CUSTOM_PROPERTIES
                )
                && !unique_names.contains(target.as_str());
            if is_unset_document_property {
                continue;
            }
            assert!(
                unique_names.contains(target.as_str()),
                "relationship target missing: {rel_path} -> {target}"
            );
        }
    }
}

#[test]
fn test_new_sheet_basic() {
    let mut wb = Workbook::new();
    let idx = wb.new_sheet("Sheet2").unwrap();
    assert_eq!(idx, 1);
    assert_eq!(wb.sheet_names(), vec!["Sheet1", "Sheet2"]);
}

#[test]
fn test_sparse_worksheet_paths_save_with_package_integrity() {
    let mut wb = Workbook::new();
    let first_rid = wb.workbook_xml.sheets.sheets[0].r_id.clone();
    wb.workbook_rels
        .relationships
        .iter_mut()
        .find(|relationship| relationship.id == first_rid)
        .unwrap()
        .target = "worksheets/sheet2.xml".to_string();
    wb.sheet_paths[0] = "xl/worksheets/sheet2.xml".to_string();
    let worksheet_override = wb
        .content_types
        .overrides
        .iter_mut()
        .find(|entry| entry.content_type == mime_types::WORKSHEET)
        .unwrap();
    worksheet_override.part_name = "/xl/worksheets/sheet2.xml".to_string();

    wb.new_sheet("Added").unwrap();
    assert_eq!(wb.sheet_part_path(0), "xl/worksheets/sheet2.xml");
    assert_eq!(wb.sheet_part_path(1), "xl/worksheets/sheet1.xml");
    let bytes = wb.save_to_buffer().unwrap();
    assert_package_integrity(&bytes);
}

#[test]
fn test_new_sheet_skips_unknown_worksheet_path_collision() {
    let mut wb = Workbook::new();
    let first_rid = wb.workbook_xml.sheets.sheets[0].r_id.clone();
    wb.workbook_rels
        .relationships
        .iter_mut()
        .find(|relationship| relationship.id == first_rid)
        .unwrap()
        .target = "worksheets/sheet9.xml".to_string();
    wb.sheet_paths[0] = "xl/worksheets/sheet9.xml".to_string();
    wb.content_types
        .overrides
        .iter_mut()
        .find(|entry| entry.content_type == mime_types::WORKSHEET)
        .unwrap()
        .part_name = "/xl/worksheets/sheet9.xml".to_string();
    wb.unknown_parts
        .push(("xl/worksheets/sheet1.xml".to_string(), b"reserved".to_vec()));

    wb.new_sheet("Added").unwrap();

    assert_eq!(wb.sheet_part_path(1), "xl/worksheets/sheet2.xml");
}

#[test]
fn test_new_sheet_duplicate_returns_error() {
    let mut wb = Workbook::new();
    let result = wb.new_sheet("Sheet1");
    assert!(result.is_err());
    assert!(matches!(
        result.unwrap_err(),
        Error::SheetAlreadyExists { .. }
    ));
}

#[test]
fn test_new_sheet_invalid_name_returns_error() {
    let mut wb = Workbook::new();
    let result = wb.new_sheet("Bad/Name");
    assert!(result.is_err());
    assert!(matches!(result.unwrap_err(), Error::InvalidSheetName(_)));
}

#[test]
fn test_delete_sheet_basic() {
    let mut wb = Workbook::new();
    wb.new_sheet("Sheet2").unwrap();
    wb.delete_sheet("Sheet1").unwrap();
    assert_eq!(wb.sheet_names(), vec!["Sheet2"]);
}

#[test]
fn test_delete_sheet_keeps_parallel_vecs_in_sync() {
    let mut wb = Workbook::new();
    wb.new_sheet("Sheet2").unwrap();
    wb.new_sheet("Sheet3").unwrap();

    // Add comments to Sheet2 (middle sheet).
    wb.add_comment(
        "Sheet2",
        &crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Test".to_string(),
            text: "note".to_string(),
        },
    )
    .unwrap();

    // Delete the middle sheet and verify no panic.
    wb.delete_sheet("Sheet2").unwrap();
    assert_eq!(wb.sheet_names(), vec!["Sheet1", "Sheet3"]);

    // After deletion, adding a comment to Sheet3 (now index 1)
    // should work without index mismatch.
    wb.add_comment(
        "Sheet3",
        &crate::comment::CommentConfig {
            cell: "B2".to_string(),
            author: "Test".to_string(),
            text: "note2".to_string(),
        },
    )
    .unwrap();
}

#[test]
fn test_delete_sheet_reindexes_local_names_and_all_active_tabs() {
    use sheetkit_xml::workbook::{DefinedName, DefinedNames};

    let mut wb = Workbook::new();
    wb.new_sheet("Sheet2").unwrap();
    wb.new_sheet("Sheet3").unwrap();
    wb.set_defined_name("OnFirst", "Sheet1!$A$1", Some("Sheet1"), None)
        .unwrap();
    wb.set_defined_name("OnSecond", "Sheet2!$A$1", Some("Sheet2"), None)
        .unwrap();
    wb.set_defined_name("OnThird", "Sheet3!$A$1", Some("Sheet3"), None)
        .unwrap();
    wb.workbook_xml
        .defined_names
        .get_or_insert_with(|| DefinedNames {
            defined_names: vec![],
        })
        .defined_names
        .push(DefinedName {
            name: "Global".to_string(),
            value: "Sheet3!$B$2".to_string(),
            ..Default::default()
        });
    let views = wb.workbook_xml.book_views.as_mut().unwrap();
    let mut extra_view = views.workbook_views[0].clone();
    views.workbook_views[0].active_tab = Some(1);
    extra_view.active_tab = Some(99);
    views.workbook_views.push(extra_view);

    wb.delete_sheet("Sheet2").unwrap();

    let names = wb.workbook_xml.defined_names.as_ref().unwrap();
    assert!(names
        .defined_names
        .iter()
        .all(|name| name.name != "OnSecond"));
    assert_eq!(
        names
            .defined_names
            .iter()
            .find(|name| name.name == "OnThird")
            .unwrap()
            .local_sheet_id,
        Some(1)
    );
    assert_eq!(
        wb.workbook_xml
            .book_views
            .as_ref()
            .unwrap()
            .workbook_views
            .iter()
            .map(|view| view.active_tab)
            .collect::<Vec<_>>(),
        vec![Some(1), Some(1)]
    );
}

#[test]
fn test_delete_last_sheet_returns_error() {
    let mut wb = Workbook::new();
    let result = wb.delete_sheet("Sheet1");
    assert!(result.is_err());
}

#[test]
fn test_delete_nonexistent_sheet_returns_error() {
    let mut wb = Workbook::new();
    let result = wb.delete_sheet("NoSuchSheet");
    assert!(result.is_err());
    assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
}

#[test]
fn test_set_sheet_name_basic() {
    let mut wb = Workbook::new();
    wb.set_sheet_name("Sheet1", "Renamed").unwrap();
    assert_eq!(wb.sheet_names(), vec!["Renamed"]);
}

#[test]
fn test_set_sheet_name_to_existing_returns_error() {
    let mut wb = Workbook::new();
    wb.new_sheet("Sheet2").unwrap();
    let result = wb.set_sheet_name("Sheet1", "Sheet2");
    assert!(result.is_err());
    assert!(matches!(
        result.unwrap_err(),
        Error::SheetAlreadyExists { .. }
    ));
}

#[test]
fn test_copy_sheet_basic() {
    let mut wb = Workbook::new();
    let idx = wb.copy_sheet("Sheet1", "Sheet1 Copy").unwrap();
    assert_eq!(idx, 1);
    assert_eq!(wb.sheet_names(), vec!["Sheet1", "Sheet1 Copy"]);
}

#[test]
fn test_copy_sheet_clones_mixed_relationship_graph_and_roundtrips() {
    use crate::chart::{ChartConfig, ChartSeries, ChartType};
    use crate::hyperlink::HyperlinkType;
    use crate::table::{TableColumn, TableConfig};

    let mut wb = Workbook::new();
    wb.set_cell_hyperlink(
        "Sheet1",
        "A1",
        HyperlinkType::External("https://example.com/source".to_string()),
        Some("Source"),
        None,
    )
    .unwrap();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "B2".to_string(),
            author: "Author".to_string(),
            text: "Copied note".to_string(),
        },
    )
    .unwrap();
    wb.add_threaded_comment(
        "Sheet1",
        "C3",
        &crate::threaded_comment::ThreadedCommentInput {
            author: "Author".to_string(),
            text: "Copied thread".to_string(),
            parent_id: None,
        },
    )
    .unwrap();
    wb.add_form_control(
        "Sheet1",
        crate::control::FormControlConfig::button("D4", "Copied control"),
    )
    .unwrap();
    wb.add_table(
        "Sheet1",
        &TableConfig {
            name: "SourceTable".to_string(),
            display_name: "SourceTable".to_string(),
            range: "A1:B3".to_string(),
            columns: vec![
                TableColumn {
                    name: "Name".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
                TableColumn {
                    name: "Value".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
            ],
            ..TableConfig::default()
        },
    )
    .unwrap();
    wb.add_chart(
        "Sheet1",
        "E1",
        "L10",
        &ChartConfig {
            chart_type: ChartType::Line,
            title: None,
            series: vec![ChartSeries {
                name: "Series".to_string(),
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

    let source = wb.save_to_buffer().unwrap();
    let mut wb = Workbook::open_from_buffer(&source).unwrap();

    wb.copy_sheet("Sheet1", "Copied").unwrap();

    let copied_link = wb.get_cell_hyperlink("Copied", "A1").unwrap().unwrap();
    assert_eq!(
        copied_link.link_type,
        HyperlinkType::External("https://example.com/source".to_string())
    );
    assert_eq!(wb.get_comments("Copied").unwrap().len(), 1);
    assert_eq!(wb.get_threaded_comments("Copied").unwrap().len(), 1);
    assert_eq!(wb.get_form_controls("Copied").unwrap().len(), 1);
    let copied_tables = wb.get_tables("Copied").unwrap();
    assert_eq!(copied_tables.len(), 1);
    assert_ne!(copied_tables[0].name, "SourceTable");
    assert_eq!(wb.drawings.len(), 2);
    assert_eq!(wb.charts.len() + wb.raw_charts.len(), 2);

    wb.delete_sheet("Sheet1").unwrap();
    let bytes = wb.save_to_buffer().unwrap();
    assert_package_integrity(&bytes);
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes.clone())).unwrap();
    let names: Vec<String> = (0..archive.len())
        .map(|index| archive.by_index(index).unwrap().name().to_string())
        .collect();
    let unique_names: std::collections::HashSet<&str> = names.iter().map(String::as_str).collect();
    assert_eq!(names.len(), unique_names.len());
    assert_eq!(
        names
            .iter()
            .filter(|name| name.starts_with("xl/charts/chart"))
            .count(),
        1
    );
    let mut reopened = Workbook::open_from_buffer(&bytes).unwrap();
    assert_eq!(reopened.sheet_names(), vec!["Copied"]);
    assert!(reopened
        .get_cell_hyperlink("Copied", "A1")
        .unwrap()
        .is_some());
    assert_eq!(reopened.get_comments("Copied").unwrap().len(), 1);
    assert_eq!(reopened.get_threaded_comments("Copied").unwrap().len(), 1);
    assert_eq!(reopened.get_form_controls("Copied").unwrap().len(), 1);
    assert_eq!(reopened.get_tables("Copied").unwrap().len(), 1);
}

#[test]
fn test_delete_sheet_retargets_threaded_comments_by_surviving_sheet() {
    let mut wb = Workbook::new();
    wb.new_sheet("Second").unwrap();
    wb.new_sheet("Third").unwrap();
    for (sheet, text) in [("Second", "Second thread"), ("Third", "Third thread")] {
        wb.add_threaded_comment(
            sheet,
            "A1",
            &crate::threaded_comment::ThreadedCommentInput {
                author: "Author".to_string(),
                text: text.to_string(),
                parent_id: None,
            },
        )
        .unwrap();
    }

    wb.delete_sheet("Sheet1").unwrap();
    let bytes = wb.save_to_buffer().unwrap();
    let reopened = Workbook::open_from_buffer(&bytes).unwrap();

    assert_eq!(
        reopened.get_threaded_comments("Second").unwrap()[0].text,
        "Second thread"
    );
    assert_eq!(
        reopened.get_threaded_comments("Third").unwrap()[0].text,
        "Third thread"
    );
}

#[test]
fn test_delete_last_threaded_sheet_removes_comment_parts_and_keeps_persons() {
    let mut wb = Workbook::new();
    wb.new_sheet("Survivor").unwrap();
    wb.add_threaded_comment(
        "Sheet1",
        "A1",
        &crate::threaded_comment::ThreadedCommentInput {
            author: "Author".to_string(),
            text: "Removed thread".to_string(),
            parent_id: None,
        },
    )
    .unwrap();

    wb.delete_sheet("Sheet1").unwrap();
    let bytes = wb.save_to_buffer().unwrap();
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes.clone())).unwrap();
    let names: Vec<String> = (0..archive.len())
        .map(|index| archive.by_index(index).unwrap().name().to_string())
        .collect();
    assert!(!names
        .iter()
        .any(|name| name.starts_with("xl/threadedComments/")));
    assert!(names.iter().any(|name| name == "xl/persons/person.xml"));

    let reopened = Workbook::open_from_buffer(&bytes).unwrap();
    assert_eq!(reopened.get_persons().len(), 1);
    assert!(!reopened.content_types.overrides.iter().any(|entry| {
        entry.content_type == sheetkit_xml::threaded_comment::THREADED_COMMENTS_CONTENT_TYPE
    }));
}

#[test]
fn test_untouched_lazy_threaded_comments_survive_save() {
    let mut wb = Workbook::new();
    wb.add_threaded_comment(
        "Sheet1",
        "A1",
        &crate::threaded_comment::ThreadedCommentInput {
            author: "Author".to_string(),
            text: "Deferred thread".to_string(),
            parent_id: None,
        },
    )
    .unwrap();
    let original = wb.save_to_buffer().unwrap();
    let options = OpenOptions::new().read_mode(ReadMode::Lazy);
    let lazy = Workbook::open_from_buffer_with_options(&original, &options).unwrap();

    let saved = lazy.save_to_buffer().unwrap();
    let reopened = Workbook::open_from_buffer(&saved).unwrap();

    let comments = reopened.get_threaded_comments("Sheet1").unwrap();
    assert_eq!(comments.len(), 1);
    assert_eq!(comments[0].text, "Deferred thread");
    assert_eq!(reopened.get_persons().len(), 1);
}

#[test]
fn test_copy_sheet_rejects_unsupported_relationship_atomically() {
    let mut wb = Workbook::new();
    wb.worksheet_rels.insert(
        0,
        Relationships {
            xmlns: sheetkit_xml::namespaces::PACKAGE_RELATIONSHIPS.to_string(),
            relationships: vec![Relationship {
                id: "rId1".to_string(),
                rel_type: rel_types::PIVOT_TABLE.to_string(),
                target: "../pivotTables/pivotTable1.xml".to_string(),
                target_mode: None,
            }],
        },
    );
    let before_names: Vec<String> = wb.sheet_names().into_iter().map(str::to_string).collect();
    let before_sheet_count = wb.workbook_xml.sheets.sheets.len();

    let error = wb.copy_sheet("Sheet1", "Copied").unwrap_err();

    assert!(matches!(error, Error::InvalidArgument(_)));
    assert_eq!(
        wb.sheet_names(),
        before_names.iter().map(String::as_str).collect::<Vec<_>>()
    );
    assert_eq!(wb.workbook_xml.sheets.sheets.len(), before_sheet_count);
}

fn assert_copy_rejected_without_mutation(mut wb: Workbook) {
    let before_names: Vec<String> = wb.sheet_names().into_iter().map(str::to_string).collect();
    assert!(matches!(
        wb.copy_sheet("Sheet1", "Copied"),
        Err(Error::InvalidArgument(_))
    ));
    assert_eq!(
        wb.sheet_names(),
        before_names.iter().map(String::as_str).collect::<Vec<_>>()
    );
}

#[test]
fn test_copy_sheet_rejects_unresolved_supported_relationships() {
    let relationship = |rel_type: &str, target: &str| Relationship {
        id: "rId99".to_string(),
        rel_type: rel_type.to_string(),
        target: target.to_string(),
        target_mode: None,
    };

    let mut comments = Workbook::new();
    comments
        .add_comment(
            "Sheet1",
            &crate::comment::CommentConfig {
                cell: "A1".to_string(),
                author: "Author".to_string(),
                text: "Note".to_string(),
            },
        )
        .unwrap();
    comments
        .worksheet_rels
        .entry(0)
        .or_insert_with(crate::workbook_paths::default_relationships)
        .relationships
        .push(relationship(rel_types::COMMENTS, "../comments99.xml"));
    assert_copy_rejected_without_mutation(comments);

    let mut vml = Workbook::new();
    vml.sheet_vml[0] = Some(b"<xml/>".to_vec());
    vml.worksheet_rels
        .entry(0)
        .or_insert_with(crate::workbook_paths::default_relationships)
        .relationships
        .push(relationship(
            rel_types::VML_DRAWING,
            "../drawings/vmlDrawing99.vml",
        ));
    assert_copy_rejected_without_mutation(vml);

    let mut table = Workbook::new();
    table
        .worksheet_rels
        .entry(0)
        .or_insert_with(crate::workbook_paths::default_relationships)
        .relationships
        .push(relationship(rel_types::TABLE, "../tables/table99.xml"));
    assert_copy_rejected_without_mutation(table);

    let mut threaded = Workbook::new();
    threaded
        .add_threaded_comment(
            "Sheet1",
            "A1",
            &crate::threaded_comment::ThreadedCommentInput {
                author: "Author".to_string(),
                text: "Thread".to_string(),
                parent_id: None,
            },
        )
        .unwrap();
    threaded
        .worksheet_rels
        .entry(0)
        .or_insert_with(crate::workbook_paths::default_relationships)
        .relationships
        .push(relationship(
            sheetkit_xml::threaded_comment::REL_TYPE_THREADED_COMMENT,
            "../threadedComments/threadedComment99.xml",
        ));
    assert_copy_rejected_without_mutation(threaded);

    let mut printer = Workbook::new();
    printer
        .worksheet_rels
        .entry(0)
        .or_insert_with(crate::workbook_paths::default_relationships)
        .relationships
        .push(relationship(
            rel_types::PRINTER_SETTINGS,
            "../printerSettings/printerSettings99.bin",
        ));
    assert_copy_rejected_without_mutation(printer);
}

/// Change the text of the first drawing.
fn replace_in_drawing(workbook: &mut Workbook, old: &str, new: &str) {
    let (path, drawing) = &mut workbook.drawings[0];
    let xml = std::str::from_utf8(drawing.as_bytes()).unwrap();
    assert!(xml.contains(old), "{xml}");
    let xml = xml.replacen(old, new, 1);
    *drawing = crate::workbook::drawing_doc::DrawingDoc::parse(path, xml.as_bytes()).unwrap();
}

#[test]
fn test_copy_sheet_rejects_missing_drawing_relationships_and_rids() {
    use crate::chart::{ChartConfig, ChartSeries, ChartType};
    let config = ChartConfig {
        chart_type: ChartType::Line,
        title: None,
        series: vec![ChartSeries {
            name: "Series".to_string(),
            categories: "Sheet1!$A$1:$A$3".to_string(),
            values: "Sheet1!$B$1:$B$3".to_string(),
            x_values: None,
            bubble_sizes: None,
        }],
        show_legend: false,
        view_3d: None,
    };

    let mut missing_rels = Workbook::new();
    missing_rels
        .add_chart("Sheet1", "E1", "L10", &config)
        .unwrap();
    missing_rels.drawing_rels.clear();
    assert_copy_rejected_without_mutation(missing_rels);

    let mut missing_rid = Workbook::new();
    missing_rid
        .add_chart("Sheet1", "E1", "L10", &config)
        .unwrap();
    replace_in_drawing(&mut missing_rid, "r:id=\"rId1\"", "r:id=\"missing\"");
    assert_copy_rejected_without_mutation(missing_rid);
}

#[test]
fn test_copy_sheet_rejects_unresolved_worksheet_rids_atomically() {
    let mut drawing = Workbook::new();
    drawing.worksheets[0].1.get_mut().unwrap().drawing =
        Some(sheetkit_xml::worksheet::DrawingRef {
            r_id: "missingDrawing".to_string(),
        });
    assert_copy_rejected_without_mutation(drawing);

    let mut legacy = Workbook::new();
    legacy.worksheets[0].1.get_mut().unwrap().legacy_drawing =
        Some(sheetkit_xml::worksheet::LegacyDrawingRef {
            r_id: "missingLegacy".to_string(),
        });
    assert_copy_rejected_without_mutation(legacy);

    let mut hyperlink = Workbook::new();
    hyperlink.worksheets[0].1.get_mut().unwrap().hyperlinks =
        Some(sheetkit_xml::worksheet::Hyperlinks {
            hyperlinks: vec![sheetkit_xml::worksheet::Hyperlink {
                reference: "A1".to_string(),
                r_id: Some("missingHyperlink".to_string()),
                ..Default::default()
            }],
        });
    assert_copy_rejected_without_mutation(hyperlink);

    let mut table = Workbook::new();
    table.worksheets[0].1.get_mut().unwrap().table_parts =
        Some(sheetkit_xml::worksheet::TableParts {
            count: Some(1),
            table_parts: vec![sheetkit_xml::worksheet::TablePart {
                r_id: "missingTable".to_string(),
            }],
        });
    assert_copy_rejected_without_mutation(table);

    let mut page_setup = Workbook::new();
    page_setup.worksheets[0].1.get_mut().unwrap().page_setup =
        Some(sheetkit_xml::worksheet::PageSetup {
            r_id: Some("missingPrinter".to_string()),
            ..Default::default()
        });
    assert_copy_rejected_without_mutation(page_setup);
}

#[test]
fn test_copy_sheet_clones_image_and_source_delete_keeps_copy() {
    use crate::image::{ImageConfig, ImageFormat};
    let mut wb = Workbook::new();
    wb.add_image(
        "Sheet1",
        &ImageConfig {
            data: vec![0x89, 0x50, 0x4e, 0x47],
            format: ImageFormat::Png,
            from_cell: "B2".to_string(),
            width_px: 32,
            height_px: 32,
        },
    )
    .unwrap();

    wb.copy_sheet("Sheet1", "Copied").unwrap();
    assert_eq!(wb.images.len(), 2);
    assert_ne!(wb.images[0].0, wb.images[1].0);
    assert_eq!(wb.images[0].1, wb.images[1].1);

    wb.delete_sheet("Sheet1").unwrap();
    assert_eq!(wb.images.len(), 1);
    let bytes = wb.save_to_buffer().unwrap();
    assert_package_integrity(&bytes);
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes.clone())).unwrap();
    let media_count = (0..archive.len())
        .filter(|index| {
            archive
                .by_index(*index)
                .unwrap()
                .name()
                .starts_with("xl/media/")
        })
        .count();
    assert_eq!(media_count, 1);
    Workbook::open_from_buffer(&bytes).unwrap();
}

#[test]
fn test_delete_sheet_retains_image_referenced_by_surviving_drawing() {
    use crate::image::{ImageConfig, ImageFormat};
    let config = ImageConfig {
        data: vec![0x89, 0x50, 0x4e, 0x47],
        format: ImageFormat::Png,
        from_cell: "B2".to_string(),
        width_px: 32,
        height_px: 32,
    };
    let mut wb = Workbook::new();
    wb.add_image("Sheet1", &config).unwrap();
    wb.new_sheet("Survivor").unwrap();
    wb.add_image("Survivor", &config).unwrap();
    let shared_image_path = wb.images[0].0.clone();
    let survivor_drawing_idx = wb.worksheet_drawings[&1];
    let survivor_drawing_path = wb.drawings[survivor_drawing_idx].0.clone();
    wb.drawing_rels
        .get_mut(&survivor_drawing_idx)
        .unwrap()
        .relationships[0]
        .target = crate::workbook_paths::relative_relationship_target(
        &survivor_drawing_path,
        &shared_image_path,
    );
    wb.images.remove(1);

    wb.delete_sheet("Sheet1").unwrap();

    assert_eq!(wb.images.len(), 1);
    assert_eq!(wb.images[0].0, shared_image_path);
    let bytes = wb.save_to_buffer().unwrap();
    assert_package_integrity(&bytes);
}

#[test]
fn test_copy_sheet_remaps_threaded_reply_ids() {
    let mut wb = Workbook::new();
    let root_id = wb
        .add_threaded_comment(
            "Sheet1",
            "A1",
            &crate::threaded_comment::ThreadedCommentInput {
                author: "Author".to_string(),
                text: "Root".to_string(),
                parent_id: None,
            },
        )
        .unwrap();
    wb.add_threaded_comment(
        "Sheet1",
        "A1",
        &crate::threaded_comment::ThreadedCommentInput {
            author: "Author".to_string(),
            text: "Reply".to_string(),
            parent_id: Some(root_id),
        },
    )
    .unwrap();

    wb.copy_sheet("Sheet1", "Copied").unwrap();
    let source = wb.sheet_threaded_comments[0].as_ref().unwrap();
    let copied = wb.sheet_threaded_comments[1].as_ref().unwrap();
    let source_ids: std::collections::HashSet<&str> = source
        .comments
        .iter()
        .map(|comment| comment.id.as_str())
        .collect();
    assert!(copied
        .comments
        .iter()
        .all(|comment| !source_ids.contains(comment.id.as_str())));
    assert_eq!(
        copied.comments[1].parent_id.as_deref(),
        Some(copied.comments[0].id.as_str())
    );
    assert_eq!(source.comments[0].person_id, copied.comments[0].person_id);
}

#[test]
fn test_copy_sheet_table_id_overflow_is_atomic() {
    use crate::table::{TableColumn, TableConfig};
    let mut wb = Workbook::new();
    wb.add_table(
        "Sheet1",
        &TableConfig {
            name: "AtLimit".to_string(),
            display_name: "AtLimit".to_string(),
            range: "A1:A2".to_string(),
            columns: vec![TableColumn {
                name: "Value".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            }],
            ..TableConfig::default()
        },
    )
    .unwrap();
    wb.tables[0].1.id = u32::MAX;
    assert_copy_rejected_without_mutation(wb);
}

#[test]
fn test_delete_sheet_rejects_pivot_and_slicer_closure_atomically() {
    use crate::workbook::aux::AuxCategory;
    for rel_type in [rel_types::PIVOT_TABLE, rel_types::SLICER] {
        let mut wb = Workbook::new();
        wb.new_sheet("Survivor").unwrap();
        wb.worksheet_rels.insert(
            0,
            Relationships {
                xmlns: sheetkit_xml::namespaces::PACKAGE_RELATIONSHIPS.to_string(),
                relationships: vec![Relationship {
                    id: "rId1".to_string(),
                    rel_type: rel_type.to_string(),
                    target: "../unsupported/part1.xml".to_string(),
                    target_mode: None,
                }],
            },
        );
        wb.deferred_parts.insert(
            "xl/pivotTables/pivotTable1.xml".to_string(),
            b"deferred".to_vec(),
        );
        assert!(matches!(
            wb.delete_sheet("Sheet1"),
            Err(Error::InvalidArgument(_))
        ));
        assert_eq!(wb.sheet_names(), vec!["Sheet1", "Survivor"]);
        assert!(wb.deferred_parts.has_category(AuxCategory::PivotTables));
    }
}

#[test]
fn test_copy_sheet_skips_unknown_part_path_collisions() {
    use crate::chart::{ChartConfig, ChartSeries, ChartType};

    let mut wb = Workbook::new();
    wb.add_chart(
        "Sheet1",
        "E1",
        "L10",
        &ChartConfig {
            chart_type: ChartType::Line,
            title: None,
            series: vec![ChartSeries {
                name: "Series".to_string(),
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
    wb.unknown_parts.extend([
        ("xl/drawings/drawing2.xml".to_string(), b"opaque".to_vec()),
        ("xl/charts/chart2.xml".to_string(), b"opaque".to_vec()),
    ]);

    wb.copy_sheet("Sheet1", "Copied").unwrap();

    assert!(wb
        .drawings
        .iter()
        .any(|(path, _)| path == "xl/drawings/drawing3.xml"));
    assert!(wb
        .charts
        .iter()
        .any(|(path, _)| path == "xl/charts/chart3.xml"));
}

#[test]
fn test_normal_drawing_chart_and_image_allocation_skips_reserved_paths() {
    use crate::chart::{ChartConfig, ChartSeries, ChartType};
    use crate::image::{ImageConfig, ImageFormat};
    let mut wb = Workbook::new();
    wb.unknown_parts.extend([
        ("xl/drawings/drawing1.xml".to_string(), b"opaque".to_vec()),
        ("xl/charts/chart1.xml".to_string(), b"opaque".to_vec()),
        ("xl/media/image1.png".to_string(), b"opaque".to_vec()),
    ]);
    wb.content_types.overrides.extend([
        ContentTypeOverride {
            part_name: "/xl/drawings/drawing2.xml".to_string(),
            content_type: mime_types::DRAWING.to_string(),
        },
        ContentTypeOverride {
            part_name: "/xl/charts/chart2.xml".to_string(),
            content_type: mime_types::CHART.to_string(),
        },
    ]);
    wb.add_chart(
        "Sheet1",
        "E1",
        "L10",
        &ChartConfig {
            chart_type: ChartType::Line,
            title: None,
            series: vec![ChartSeries {
                name: "Series".to_string(),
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
    wb.add_image(
        "Sheet1",
        &ImageConfig {
            data: vec![0x89, 0x50, 0x4e, 0x47],
            format: ImageFormat::Png,
            from_cell: "B2".to_string(),
            width_px: 32,
            height_px: 32,
        },
    )
    .unwrap();

    assert_eq!(wb.drawings[0].0, "xl/drawings/drawing3.xml");
    assert_eq!(wb.charts[0].0, "xl/charts/chart3.xml");
    assert_eq!(wb.images[0].0, "xl/media/image2.png");
}

#[test]
fn test_save_allocates_comments_beside_unknown_part_without_dropping_it() {
    let mut wb = Workbook::new();
    wb.unknown_parts
        .push(("xl/comments1.xml".to_string(), b"opaque".to_vec()));
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Author".to_string(),
            text: "Note".to_string(),
        },
    )
    .unwrap();

    let saved = wb.save_to_buffer().unwrap();
    assert_eq!(zip_part(&saved, "xl/comments1.xml"), b"opaque");
    assert!(String::from_utf8(zip_part(&saved, "xl/comments2.xml"))
        .unwrap()
        .contains("Note"));
    assert_eq!(wb.unknown_parts[0].0, "xl/comments1.xml");
    assert_eq!(wb.unknown_parts[0].1, b"opaque");
}

#[test]
fn test_save_rejects_relationship_part_collision_before_writing() {
    use crate::hyperlink::HyperlinkType;
    let mut wb = Workbook::new();
    wb.set_cell_hyperlink(
        "Sheet1",
        "A1",
        HyperlinkType::External("https://example.com".to_string()),
        None,
        None,
    )
    .unwrap();
    let rel_path = crate::workbook_paths::relationship_part_path(&wb.sheet_part_path(0));
    wb.unknown_parts
        .push((rel_path.clone(), b"preserved relationships".to_vec()));

    assert!(matches!(
        wb.save_to_buffer(),
        Err(Error::InvalidArgument(_))
    ));
    assert_eq!(wb.unknown_parts[0].0, rel_path);
    assert_eq!(wb.unknown_parts[0].1, b"preserved relationships");

    wb.unknown_parts.clear();
    let bytes = wb.save_to_buffer().unwrap();
    assert_package_integrity(&bytes);
}

#[test]
fn test_delete_sheet_rejects_malformed_deferred_lifecycle_part_atomically() {
    use crate::workbook::aux::AuxCategory;

    let mut wb = Workbook::new();
    wb.new_sheet("Survivor").unwrap();
    wb.worksheet_rels.insert(
        0,
        Relationships {
            xmlns: sheetkit_xml::namespaces::PACKAGE_RELATIONSHIPS.to_string(),
            relationships: vec![Relationship {
                id: "rId1".to_string(),
                rel_type: rel_types::COMMENTS.to_string(),
                target: "../comments1.xml".to_string(),
                target_mode: None,
            }],
        },
    );
    assert!(wb.deferred_parts.insert(
        "xl/comments1.xml".to_string(),
        b"<comments><broken>".to_vec(),
    ));
    assert!(wb.deferred_parts.has_category(AuxCategory::Comments));
    let before_names: Vec<String> = wb.sheet_names().into_iter().map(str::to_string).collect();

    let error = wb.delete_sheet("Sheet1").unwrap_err();

    assert!(matches!(error, Error::XmlDeserialize(_)));
    assert_eq!(
        wb.sheet_names(),
        before_names.iter().map(String::as_str).collect::<Vec<_>>()
    );
    assert!(wb.deferred_parts.has_category(AuxCategory::Comments));
}

#[test]
fn test_get_sheet_index() {
    let mut wb = Workbook::new();
    wb.new_sheet("Sheet2").unwrap();
    assert_eq!(wb.get_sheet_index("Sheet1"), Some(0));
    assert_eq!(wb.get_sheet_index("Sheet2"), Some(1));
    assert_eq!(wb.get_sheet_index("Nonexistent"), None);
}

#[test]
fn test_get_active_sheet_default() {
    let wb = Workbook::new();
    assert_eq!(wb.get_active_sheet(), "Sheet1");
}

#[test]
fn test_get_active_sheet_is_safe_for_empty_workbook() {
    let mut wb = Workbook::new();
    wb.worksheets.clear();

    assert_eq!(wb.get_active_sheet(), "");
}

#[test]
fn test_set_active_sheet() {
    let mut wb = Workbook::new();
    wb.new_sheet("Sheet2").unwrap();
    wb.set_active_sheet("Sheet2").unwrap();
    assert_eq!(wb.get_active_sheet(), "Sheet2");
}

#[test]
fn test_set_active_sheet_not_found() {
    let mut wb = Workbook::new();
    let result = wb.set_active_sheet("NoSuchSheet");
    assert!(result.is_err());
    assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
}

#[test]
fn test_sheet_management_roundtrip_save_open() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("sheet_mgmt.xlsx");

    let mut wb = Workbook::new();
    wb.new_sheet("Data").unwrap();
    wb.new_sheet("Summary").unwrap();
    wb.set_sheet_name("Sheet1", "Overview").unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(wb2.sheet_names(), vec!["Overview", "Data", "Summary"]);
}

#[test]
fn row_and_column_operations_name_a_missing_sheet() {
    type Operation = fn(&mut Workbook, &str) -> Result<()>;
    let operations: [(&str, Operation); 14] = [
        ("insert_rows", |wb, sheet| wb.insert_rows(sheet, 1, 1)),
        ("remove_row", |wb, sheet| wb.remove_row(sheet, 1)),
        ("duplicate_row", |wb, sheet| wb.duplicate_row(sheet, 1)),
        ("insert_cols", |wb, sheet| wb.insert_cols(sheet, "A", 1)),
        ("remove_col", |wb, sheet| wb.remove_col(sheet, "A")),
        ("set_row_height", |wb, sheet| {
            wb.set_row_height(sheet, 1, 9.0)
        }),
        ("get_row_height", |wb, sheet| {
            wb.get_row_height(sheet, 1).map(drop)
        }),
        ("set_row_visible", |wb, sheet| {
            wb.set_row_visible(sheet, 1, false)
        }),
        ("get_row_visible", |wb, sheet| {
            wb.get_row_visible(sheet, 1).map(drop)
        }),
        ("get_col_width", |wb, sheet| {
            wb.get_col_width(sheet, "A").map(drop)
        }),
        ("set_col_visible", |wb, sheet| {
            wb.set_col_visible(sheet, "A", false)
        }),
        ("get_col_visible", |wb, sheet| {
            wb.get_col_visible(sheet, "A").map(drop)
        }),
        ("get_rows", |wb, sheet| wb.get_rows(sheet).map(drop)),
        ("get_cols", |wb, sheet| wb.get_cols(sheet).map(drop)),
    ];
    for (name, operation) in operations {
        let result = operation(&mut Workbook::new(), "NoSheet");
        assert!(
            matches!(&result, Err(Error::SheetNotFound { name }) if name == "NoSheet"),
            "{name}: {result:?}"
        );
    }
}

#[test]
fn test_workbook_insert_rows() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "stay").unwrap();
    wb.set_cell_value("Sheet1", "A2", "shift").unwrap();
    wb.insert_rows("Sheet1", 2, 1).unwrap();

    assert_eq!(
        wb.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("stay".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", "A3").unwrap(),
        CellValue::String("shift".to_string())
    );
    assert_eq!(wb.get_cell_value("Sheet1", "A2").unwrap(), CellValue::Empty);
}

#[test]
fn test_zero_count_structural_edits_leave_lazy_sheet_clean() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("zero_count_structural_edit.xlsx");
    Workbook::new().save(&path).unwrap();

    let mut wb = Workbook::open(&path).unwrap();
    assert!(!wb.is_sheet_dirty(0));

    wb.insert_rows("Sheet1", 1, 0).unwrap();
    wb.insert_cols("Sheet1", "A", 0).unwrap();

    assert!(!wb.is_sheet_dirty(0));
}

#[test]
fn test_workbook_insert_rows_updates_formula_and_ranges() {
    let mut wb = Workbook::new();
    wb.set_cell_value(
        "Sheet1",
        "C1",
        CellValue::Formula {
            expr: "SUM(A2:B2)".to_string(),
            result: None,
        },
    )
    .unwrap();
    wb.add_data_validation(
        "Sheet1",
        &crate::validation::DataValidationConfig::whole_number("A2:A5", 1, 9),
    )
    .unwrap();
    wb.set_auto_filter("Sheet1", "A2:B10").unwrap();
    wb.merge_cells("Sheet1", "A2", "B3").unwrap();

    wb.insert_rows("Sheet1", 2, 1).unwrap();

    match wb.get_cell_value("Sheet1", "C1").unwrap() {
        CellValue::Formula { expr, .. } => assert_eq!(expr, "SUM(A3:B3)"),
        other => panic!("expected formula, got {other:?}"),
    }

    let validations = wb.get_data_validations("Sheet1").unwrap();
    assert_eq!(validations.len(), 1);
    assert_eq!(validations[0].sqref, "A3:A6");

    let merges = wb.get_merge_cells("Sheet1").unwrap();
    assert_eq!(merges, vec!["A3:B4".to_string()]);

    let ws = wb.worksheet_ref("Sheet1").unwrap();
    assert_eq!(ws.auto_filter.as_ref().unwrap().reference, "A3:B11");
}

#[test]
fn test_structural_edit_updates_target_references_workbook_wide() {
    let mut wb = Workbook::new();
    wb.new_sheet("Other").unwrap();
    wb.new_sheet("다른 시트").unwrap();
    wb.set_cell_formula(
        "Other",
        "C1",
        "sheet1!A2+'다른 시트'!A2+A2+\"A2\"+LOG10(A2)",
    )
    .unwrap();
    wb.set_defined_name("BookRange", "Sheet1!$A$2:$A$3", None, None)
        .unwrap();
    wb.set_defined_name("LocalRange", "$A$2:$A$3", Some("Sheet1"), None)
        .unwrap();
    wb.set_defined_name("OtherRange", "$A$2:$A$3+Sheet1!A2", Some("Other"), None)
        .unwrap();
    wb.add_sparkline(
        "Other",
        &crate::sparkline::SparklineConfig::new("Sheet1!A2:A3", "B2"),
    )
    .unwrap();
    wb.add_table(
        "Sheet1",
        &crate::table::TableConfig {
            name: "ShiftedTable".into(),
            display_name: "ShiftedTable".into(),
            range: "A2:B4".into(),
            columns: vec![
                crate::table::TableColumn {
                    name: "First".into(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
                crate::table::TableColumn {
                    name: "Second".into(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
            ],
            ..Default::default()
        },
    )
    .unwrap();
    wb.set_cell_formula("Sheet1", "A2", "A2").unwrap();

    {
        let ws = wb.worksheet_mut("Sheet1").unwrap();
        let formula = ws.sheet_data.rows[0].cells[0].f.as_mut().unwrap();
        formula.t = Some("shared".into());
        formula.reference = Some("A2:B2".into());
        formula.si = Some(0);
    }

    wb.insert_rows("Sheet1", 2, 1).unwrap();

    match wb.get_cell_value("Other", "C1").unwrap() {
        CellValue::Formula { expr, .. } => {
            assert_eq!(expr, "sheet1!A3+'다른 시트'!A2+A2+\"A2\"+LOG10(A2)");
        }
        value => panic!("expected formula, got {value:?}"),
    }
    assert_eq!(
        wb.get_defined_name("BookRange", None)
            .unwrap()
            .unwrap()
            .value,
        "Sheet1!$A$3:$A$4"
    );
    assert_eq!(
        wb.get_defined_name("LocalRange", Some("Sheet1"))
            .unwrap()
            .unwrap()
            .value,
        "$A$3:$A$4"
    );
    assert_eq!(
        wb.get_defined_name("OtherRange", Some("Other"))
            .unwrap()
            .unwrap()
            .value,
        "$A$2:$A$3+Sheet1!A3"
    );
    assert_eq!(
        wb.get_sparklines("Other").unwrap()[0].data_range,
        "Sheet1!A3:A4"
    );
    assert_eq!(wb.get_sparklines("Other").unwrap()[0].location, "B2");
    let shared = wb.worksheet_ref("Sheet1").unwrap().sheet_data.rows[0].cells[0]
        .f
        .as_ref()
        .unwrap();
    // The edit turns shared formulas of the sheet into plain ones.
    assert_eq!(shared.value.as_deref(), Some("A3"));
    assert_eq!(
        (&shared.t, &shared.reference, shared.si),
        (&None, &None, None)
    );
    assert_eq!(wb.get_tables("Sheet1").unwrap()[0].range, "A3:B5");
    assert_eq!(
        wb.tables[0].1.auto_filter.as_ref().unwrap().reference,
        "A3:B5"
    );
}

#[test]
fn lazy_sparklines_are_materialized_for_copy_and_structural_edits() {
    let mut source = Workbook::new();
    source
        .add_sparkline(
            "Sheet1",
            &crate::sparkline::SparklineConfig::new("Sheet1!A2:A3", "B2"),
        )
        .unwrap();
    let bytes = source.save_to_buffer().unwrap();
    let mut workbook = Workbook::open_from_buffer(&bytes).unwrap();

    workbook.copy_sheet("Sheet1", "Copy").unwrap();
    assert_eq!(workbook.get_sparklines("Copy").unwrap().len(), 1);

    workbook.insert_rows("Sheet1", 2, 1).unwrap();
    let original = workbook.get_sparklines("Sheet1").unwrap();
    assert_eq!(original[0].data_range, "Sheet1!A3:A4");
    assert_eq!(original[0].location, "B3");
    let copied = workbook.get_sparklines("Copy").unwrap();
    assert_eq!(copied[0].data_range, "Sheet1!A3:A4");
    assert_eq!(copied[0].location, "B2");
}

#[test]
fn structural_edit_targets_sparkline_elements_not_matching_cell_references() {
    let mut source = Workbook::new();
    source.set_cell_value("Sheet1", "B2", 42).unwrap();
    source
        .add_sparkline(
            "Sheet1",
            &crate::sparkline::SparklineConfig::new("Sheet1!A2:A3", "B2"),
        )
        .unwrap();
    let bytes = source.save_to_buffer().unwrap();
    let mut workbook = Workbook::open_from_buffer(&bytes).unwrap();

    workbook.insert_rows("Sheet1", 2, 1).unwrap();

    assert_eq!(
        workbook.get_cell_value("Sheet1", "B3").unwrap(),
        CellValue::Number(42.0)
    );
    let sparklines = workbook.get_sparklines("Sheet1").unwrap();
    assert_eq!(sparklines[0].data_range, "Sheet1!A3:A4");
    assert_eq!(sparklines[0].location, "B3");
}

#[test]
fn structural_edit_shifts_sparklines_that_share_a_data_range() {
    let mut source = Workbook::new();
    for location in ["B2", "C2"] {
        source
            .add_sparkline(
                "Sheet1",
                &crate::sparkline::SparklineConfig::new("Sheet1!A2:A3", location),
            )
            .unwrap();
    }
    let bytes = source.save_to_buffer().unwrap();
    let mut workbook = Workbook::open_from_buffer(&bytes).unwrap();

    workbook.insert_rows("Sheet1", 2, 1).unwrap();

    let sparklines = workbook.get_sparklines("Sheet1").unwrap();
    assert_eq!(sparklines.len(), 2);
    assert!(sparklines
        .iter()
        .all(|sparkline| sparkline.data_range == "Sheet1!A3:A4"));
    assert_eq!(sparklines[0].location, "B3");
    assert_eq!(sparklines[1].location, "C3");
    let saved = workbook.save_to_buffer().unwrap();
    let sheet = String::from_utf8(zip_part(&saved, "xl/worksheets/sheet1.xml")).unwrap();
    assert_eq!(sheet.matches("<xm:f>Sheet1!A3:A4</xm:f>").count(), 2);
}

#[test]
fn structural_edit_moves_sparklines_added_after_the_sheet_was_read() {
    // The extension list of the source does not hold the second sparkline.
    let mut source = Workbook::new();
    source.set_cell_value("Sheet1", "B2", 42).unwrap();
    source
        .add_sparkline(
            "Sheet1",
            &crate::sparkline::SparklineConfig::new("Sheet1!A2:A3", "B2"),
        )
        .unwrap();
    let bytes = source.save_to_buffer().unwrap();
    let mut workbook = Workbook::open_from_buffer(&bytes).unwrap();
    workbook
        .add_sparkline(
            "Sheet1",
            &crate::sparkline::SparklineConfig::new("Sheet1!A4:A5", "C4"),
        )
        .unwrap();

    workbook.insert_rows("Sheet1", 2, 1).unwrap();

    let saved = workbook.save_to_buffer().unwrap();
    let reopened = Workbook::open_from_buffer(&saved).unwrap();
    let sparklines = reopened.get_sparklines("Sheet1").unwrap();
    let moved: Vec<_> = sparklines
        .iter()
        .map(|sparkline| (sparkline.data_range.as_str(), sparkline.location.as_str()))
        .collect();
    assert_eq!(moved, [("Sheet1!A3:A4", "B3"), ("Sheet1!A5:A6", "C5")]);
    assert_eq!(
        reopened.get_cell_value("Sheet1", "B3").unwrap(),
        CellValue::Number(42.0)
    );
}

#[test]
fn structural_edit_preserves_raw_sparkline_group_metadata() {
    let mut source = Workbook::new();
    source
        .add_sparkline(
            "Sheet1",
            &crate::sparkline::SparklineConfig::new("Sheet1!A2:A3", "B2"),
        )
        .unwrap();
    let bytes = source.save_to_buffer().unwrap();
    let mut workbook = Workbook::open_from_buffer(&bytes).unwrap();
    // Settings that the sparkline configuration does not model.
    let extension = &mut workbook.worksheet_mut("Sheet1").unwrap().ext_lst[0];
    extension.for_each_mut(&mut |element| {
        if element.name != "x14:sparklineGroup" {
            return;
        }
        for (name, attribute, value) in [
            ("x14:colorSeries", "rgb", "FF112233"),
            ("x14:colorAxis", "rgb", "FF445566"),
            ("x14:displayEmptyCellsAs", "val", "span"),
        ] {
            element
                .children
                .push(XmlFragmentChild::Element(XmlFragment {
                    name: name.to_string(),
                    attributes: vec![(attribute.to_string(), value.to_string())],
                    children: vec![],
                }));
        }
    });

    workbook.insert_rows("Sheet1", 2, 1).unwrap();
    let saved = workbook.save_to_buffer().unwrap();
    let sheet = String::from_utf8(zip_part(&saved, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(sheet.contains("colorSeries rgb=\"FF112233\""));
    assert!(sheet.contains("colorAxis rgb=\"FF445566\""));
    assert!(sheet.contains("displayEmptyCellsAs val=\"span\""));
    assert!(sheet.contains("Sheet1!A3:A4"));
    assert!(sheet.contains("<xm:sqref>B3</xm:sqref>"));
}

#[test]
fn structural_edit_preserves_advanced_raw_chart_and_drawing_fragments() {
    let mut source = Workbook::new();
    source.set_cell_value("Sheet1", "A2", 1).unwrap();
    source.set_cell_value("Sheet1", "B2", 2).unwrap();
    source
        .add_chart(
            "Sheet1",
            "D2",
            "J12",
            &ChartConfig {
                chart_type: ChartType::Line,
                title: None,
                series: vec![ChartSeries {
                    name: "Series".into(),
                    categories: "Sheet1!A2:A2".into(),
                    values: "Sheet1!B2:B2".into(),
                    x_values: None,
                    bubble_sizes: None,
                }],
                show_legend: false,
                view_3d: None,
            },
        )
        .unwrap();
    source
        .add_image(
            "Sheet1",
            &ImageConfig {
                data: vec![0x89, 0x50, 0x4e, 0x47],
                format: ImageFormat::Png,
                from_cell: "B2".into(),
                width_px: 8,
                height_px: 8,
            },
        )
        .unwrap();
    let bytes = source.save_to_buffer().unwrap();
    let drawing_path = source.drawings[0].0.clone();
    let chart_path = source.charts[0].0.clone();
    let chart = String::from_utf8(zip_part(&bytes, &chart_path)).unwrap();
    replace_in_drawing(
        &mut source,
        "</xdr:wsDr>",
        "<xdr:opaque><xdr:keep/></xdr:opaque></xdr:wsDr>",
    );
    source.raw_graph_parts.insert(
        chart_path.clone(),
        chart
            .replace("</c:chartSpace>", "<c:extLst><c:ext uri=\"{opaque}\"><c:dLbls/><c:dateAx/><c:spPr/></c:ext></c:extLst></c:chartSpace>")
            .into_bytes(),
    );
    source.dirty_graph_parts.remove(&chart_path);

    source.insert_rows("Sheet1", 2, 1).unwrap();
    let saved = source.save_to_buffer().unwrap();
    let drawing = String::from_utf8(zip_part(&saved, &drawing_path)).unwrap();
    let chart = String::from_utf8(zip_part(&saved, &chart_path)).unwrap();
    assert!(drawing.contains("<xdr:opaque><xdr:keep/></xdr:opaque>"));
    assert!(chart.contains("<c:dLbls/><c:dateAx/><c:spPr/>"));
    assert!(chart.contains("Sheet1!A3:A3"));
}

#[test]
fn structural_edit_rejects_unpatchable_raw_drawing_before_mutation() {
    let mut workbook = Workbook::new();
    workbook
        .set_cell_value("Sheet1", "A1", "unchanged")
        .unwrap();
    workbook
        .add_image(
            "Sheet1",
            &ImageConfig {
                data: vec![0x89, 0x50, 0x4e, 0x47],
                format: ImageFormat::Png,
                from_cell: "B2".into(),
                width_px: 8,
                height_px: 8,
            },
        )
        .unwrap();
    replace_in_drawing(
        &mut workbook,
        "<xdr:row>1</xdr:row>",
        "<xdr:row>?</xdr:row>",
    );

    assert!(matches!(
        workbook.insert_rows("Sheet1", 1, 1),
        Err(Error::InvalidArgument(_))
    ));
    assert_eq!(
        workbook.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("unchanged".into())
    );
}

#[test]
fn test_structural_edit_rejects_streamed_workbook_before_mutation() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "unchanged").unwrap();
    let writer = wb.new_stream_writer("Streamed").unwrap();
    wb.apply_stream_writer(writer).unwrap();

    let error = wb.insert_rows("Sheet1", 1, 1).unwrap_err();
    assert!(matches!(error, Error::InvalidArgument(_)));
    assert_eq!(
        wb.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("unchanged".into())
    );
}

#[test]
fn test_structural_edit_rejects_sheet_rows_limit_before_mutation() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "unchanged").unwrap();
    wb.sheet_rows_limit = Some(1);

    let error = wb.insert_rows("Sheet1", 1, 1).unwrap_err();
    assert!(matches!(error, Error::InvalidArgument(_)));
    assert_eq!(
        wb.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("unchanged".into())
    );
}

#[test]
fn test_structural_edit_updates_typed_chart_series_references() {
    let mut wb = Workbook::new();
    wb.add_chart(
        "Sheet1",
        "D1",
        "K10",
        &ChartConfig {
            chart_type: crate::chart::ChartType::Col,
            title: None,
            series: vec![crate::chart::ChartSeries {
                name: "sheet1!$A$2".into(),
                categories: "Sheet1!$A$2:$A$4".into(),
                values: "Sheet1!$B$2:$B$4".into(),
                x_values: None,
                bubble_sizes: None,
            }],
            show_legend: false,
            view_3d: None,
        },
    )
    .unwrap();

    wb.insert_rows("Sheet1", 2, 1).unwrap();

    let series = &wb.charts[0]
        .1
        .chart
        .plot_area
        .bar_chart
        .as_ref()
        .unwrap()
        .series[0];
    assert_eq!(
        series.tx.as_ref().unwrap().str_ref.as_ref().unwrap().f,
        "sheet1!$A$3"
    );
    assert_eq!(
        series.cat.as_ref().unwrap().str_ref.as_ref().unwrap().f,
        "Sheet1!$A$3:$A$5"
    );
    assert_eq!(
        series.val.as_ref().unwrap().num_ref.as_ref().unwrap().f,
        "Sheet1!$B$3:$B$5"
    );
}

#[test]
fn test_structural_edit_rejects_unparseable_deferred_chart_without_mutation() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("lazy_chart.xlsx");
    let mut wb = Workbook::new();
    wb.add_chart(
        "Sheet1",
        "D1",
        "K10",
        &ChartConfig {
            chart_type: crate::chart::ChartType::Col,
            title: None,
            series: vec![crate::chart::ChartSeries {
                name: "Sheet1!$A$2".into(),
                categories: "Sheet1!$A$2:$A$4".into(),
                values: "Sheet1!$B$2:$B$4".into(),
                x_values: None,
                bubble_sizes: None,
            }],
            show_legend: false,
            view_3d: None,
        },
    )
    .unwrap();
    wb.set_cell_value("Sheet1", "A1", "unchanged").unwrap();
    let chart_path = wb.charts[0].0.clone();
    wb.save(&path).unwrap();

    let mut lazy = Workbook::open(&path).unwrap();
    let malformed_chart = concat!(
        r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">"#,
        "<c:chart><c:plotArea>"
    )
    .as_bytes()
    .to_vec();
    assert!(lazy
        .deferred_parts
        .remove_path(AuxCategory::Charts, &chart_path)
        .is_some());
    assert!(lazy
        .deferred_parts
        .insert(chart_path.clone(), malformed_chart.clone()));
    let error = lazy.insert_rows("Sheet1", 2, 1).unwrap_err();
    assert!(
        matches!(&error, Error::XmlDeserialize(message) if message.starts_with(&chart_path)),
        "{error:?}"
    );
    assert!(lazy.raw_charts.is_empty());
    assert!(lazy.charts.is_empty());
    assert_eq!(
        lazy.deferred_parts
            .get_path(AuxCategory::Charts, &chart_path),
        Some(malformed_chart.as_slice())
    );
    assert_eq!(
        lazy.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("unchanged".into())
    );
    assert!(!lazy.is_sheet_dirty(0));
    lazy.save(&path).unwrap();
    let reopened = Workbook::open(&path).unwrap();
    assert_eq!(
        reopened.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("unchanged".into())
    );
}

#[test]
fn test_structural_edit_rejects_lazy_orphan_chart_before_mutation() {
    let mut workbook = Workbook::new();
    workbook.new_sheet("Sheet2").unwrap();
    workbook
        .add_chart(
            "Sheet1",
            "D1",
            "K10",
            &ChartConfig {
                chart_type: crate::chart::ChartType::Col,
                title: None,
                series: vec![crate::chart::ChartSeries {
                    name: "Sheet1!$A$1".into(),
                    categories: "Sheet1!$A$1:$A$2".into(),
                    values: "Sheet1!$B$1:$B$2".into(),
                    x_values: None,
                    bubble_sizes: None,
                }],
                show_legend: false,
                view_3d: None,
            },
        )
        .unwrap();
    let chart_path = workbook.charts[0].0.clone();
    let parseable_chart = concat!(
        r#"<chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" "#,
        r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
        r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#,
        "<chart><plotArea/></chart></chartSpace>"
    )
    .as_bytes()
    .to_vec();
    let original = workbook.save_to_buffer().unwrap();
    let options = OpenOptions::new().read_mode(ReadMode::Lazy);
    let mut lazy = Workbook::open_from_buffer_with_options(&original, &options).unwrap();
    lazy.deferred_parts
        .remove_path(AuxCategory::Charts, &chart_path);
    assert!(lazy
        .deferred_parts
        .insert(chart_path.clone(), parseable_chart.clone()));
    let drawing_path = lazy
        .worksheet_rels
        .get(&0)
        .unwrap()
        .relationships
        .iter()
        .find(|relationship| relationship.rel_type == rel_types::DRAWING)
        .map(|relationship| {
            resolve_relationship_target(&lazy.sheet_part_path(0), &relationship.target)
        })
        .unwrap();
    let drawing_rels_path = relationship_part_path(&drawing_path);
    let raw_drawing_rels = lazy
        .deferred_parts
        .get_path(AuxCategory::DrawingRels, &drawing_rels_path)
        .unwrap()
        .to_vec();
    assert!(lazy
        .deferred_parts
        .remove_path(AuxCategory::Drawings, &drawing_path)
        .is_some());
    let before = lazy.save_to_buffer().unwrap();

    let error = lazy.insert_rows("Sheet2", 1, 1).unwrap_err();

    assert!(
        matches!(&error, Error::InvalidArgument(message) if message.contains("unresolved chart owner")),
        "{error:?}"
    );
    assert!(lazy.charts.is_empty());
    assert!(lazy.raw_graph_parts.is_empty());
    assert_eq!(
        lazy.deferred_parts
            .get_path(AuxCategory::Charts, &chart_path),
        Some(parseable_chart.as_slice())
    );
    assert_eq!(
        lazy.deferred_parts
            .get_path(AuxCategory::DrawingRels, &drawing_rels_path),
        Some(raw_drawing_rels.as_slice())
    );
    assert!(lazy
        .deferred_parts
        .get_path(AuxCategory::Drawings, &drawing_path)
        .is_none());
    assert!(!lazy.is_sheet_dirty(0));
    assert!(!lazy.is_sheet_dirty(1));
    assert_eq!(lazy.save_to_buffer().unwrap(), before);
}

#[test]
fn test_duplicate_row_hydrates_filtered_target_from_raw_xml() {
    let mut workbook = Workbook::new();
    workbook.new_sheet("Selected").unwrap();
    workbook.set_cell_value("Sheet1", "A1", "source").unwrap();
    let original = workbook.save_to_buffer().unwrap();
    let options = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .sheets(vec!["Selected".to_string()]);
    let mut opened = Workbook::open_from_buffer_with_options(&original, &options).unwrap();
    let selected_raw = zip_part(&original, "xl/worksheets/sheet2.xml");

    opened.duplicate_row("Sheet1", 1).unwrap();
    let saved = opened.save_to_buffer().unwrap();

    let duplicated = opened
        .worksheet_ref("Sheet1")
        .unwrap()
        .sheet_data
        .rows
        .iter()
        .find(|row| row.r == 2)
        .unwrap();
    assert_eq!(duplicated.cells[0].r, "A2");
    assert!(!opened.is_sheet_dirty(1));
    assert_eq!(zip_part(&saved, "xl/worksheets/sheet2.xml"), selected_raw);
}

#[test]
fn test_structural_edit_preserves_untouched_sheet_raw_bytes() {
    let mut workbook = Workbook::new();
    workbook.new_sheet("Untouched").unwrap();
    let base = workbook.save_to_buffer().unwrap();
    let mut workbook = Workbook::open_from_buffer(&base).unwrap();
    let sheet_path = "xl/worksheets/sheet2.xml";
    let raw_sheet = String::from_utf8(zip_part(&base, sheet_path))
        .unwrap()
        .replacen(
            "</worksheet>",
            "<extLst><ext uri=\"{opaque}\"><opaque:payload xmlns:opaque=\"urn:test\"/></ext></extLst></worksheet>",
            1,
        )
        .into_bytes();
    workbook.raw_sheet_xml[1] = Some(raw_sheet.clone());

    workbook.insert_rows("Sheet1", 1, 1).unwrap();
    let saved = workbook.save_to_buffer().unwrap();

    assert!(!workbook.is_sheet_dirty(1));
    assert_eq!(zip_part(&saved, sheet_path), raw_sheet);
}

#[test]
fn test_structural_edit_rejects_unparsed_eager_drawing_relationships_atomically() {
    let mut workbook = Workbook::new();
    workbook
        .add_image(
            "Sheet1",
            &crate::image::ImageConfig {
                data: vec![0x89, 0x50, 0x4e, 0x47],
                format: crate::image::ImageFormat::Png,
                from_cell: "A1".to_string(),
                width_px: 1,
                height_px: 1,
            },
        )
        .unwrap();
    let base = workbook.save_to_buffer().unwrap();
    let options = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let mut opened = Workbook::open_from_buffer_with_options(&base, &options).unwrap();
    let drawing_idx = opened.worksheet_drawings[&0];
    let drawing_path = opened.drawings[drawing_idx].0.clone();
    let rels_path = relationship_part_path(&drawing_path);
    opened.drawing_rels.remove(&drawing_idx);
    opened
        .raw_graph_parts
        .insert(rels_path.clone(), b"<Relationships><Relationship".to_vec());
    let before = opened.save_to_buffer().unwrap();

    let error = opened.insert_rows("Sheet1", 1, 1).unwrap_err();

    assert!(matches!(error, Error::InvalidArgument(_)));
    assert_eq!(opened.save_to_buffer().unwrap(), before);
    assert_eq!(
        zip_part(&before, &rels_path),
        b"<Relationships><Relationship"
    );
    assert!(!opened.is_sheet_dirty(0));
}

#[test]
fn test_structural_edit_rejects_unresolved_chart_owner_on_other_sheet() {
    let mut workbook = Workbook::new();
    workbook.new_sheet("Other").unwrap();
    workbook
        .add_chart(
            "Other",
            "D1",
            "K10",
            &ChartConfig {
                chart_type: crate::chart::ChartType::Col,
                title: None,
                series: vec![crate::chart::ChartSeries {
                    name: "Other!$A$1".into(),
                    categories: "Other!$A$1:$A$2".into(),
                    values: "Other!$B$1:$B$2".into(),
                    x_values: None,
                    bubble_sizes: None,
                }],
                show_legend: false,
                view_3d: None,
            },
        )
        .unwrap();
    let base = workbook.save_to_buffer().unwrap();
    let options = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let mut opened = Workbook::open_from_buffer_with_options(&base, &options).unwrap();
    let drawing_idx = opened.worksheet_drawings[&1];
    let drawing_path = opened.drawings[drawing_idx].0.clone();
    let rels_path = relationship_part_path(&drawing_path);
    opened.drawing_rels.remove(&drawing_idx);
    opened
        .raw_graph_parts
        .insert(rels_path.clone(), b"<Relationships><Relationship".to_vec());
    let before = opened.save_to_buffer().unwrap();

    let error = opened.insert_rows("Sheet1", 1, 1).unwrap_err();

    assert!(matches!(error, Error::InvalidArgument(_)));
    assert_eq!(opened.save_to_buffer().unwrap(), before);
    assert_eq!(
        zip_part(&before, &rels_path),
        b"<Relationships><Relationship"
    );
    assert!(!opened.is_sheet_dirty(0));
    assert!(!opened.is_sheet_dirty(1));
}

#[test]
fn test_structural_edit_rejects_filtered_sheet_reference_overflow_atomically() {
    let mut workbook = Workbook::new();
    workbook.new_sheet("Filtered").unwrap();
    // A consolidation of the filtered sheet reads the last column of Sheet1.
    let element = |name: &str, attributes: &[(&str, &str)], children| XmlFragment {
        name: name.to_string(),
        attributes: attributes
            .iter()
            .map(|(name, value)| (name.to_string(), value.to_string()))
            .collect(),
        children,
    };
    let source = element("dataRef", &[("ref", "XFD1"), ("sheet", "Sheet1")], vec![]);
    let sources = element("dataRefs", &[], vec![XmlFragmentChild::Element(source)]);
    let children = vec![XmlFragmentChild::Element(sources)];
    let filtered = workbook.worksheet_mut("Filtered").unwrap();
    filtered.opaque.push(OpaqueChild {
        slot: WorksheetSlot::DataConsolidate,
        fragment: element("dataConsolidate", &[], children),
    });
    let original = workbook.save_to_buffer().unwrap();
    let options = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .sheets(vec!["Sheet1".to_string()]);
    let mut opened = Workbook::open_from_buffer_with_options(&original, &options).unwrap();
    let before = opened.save_to_buffer().unwrap();

    let error = opened.insert_cols("Sheet1", "A", 1).unwrap_err();

    assert!(matches!(error, Error::InvalidColumnNumber(_)));
    assert_eq!(opened.save_to_buffer().unwrap(), before);
    assert!(!opened.is_sheet_dirty(0));
    assert!(!opened.is_sheet_dirty(1));
}

#[test]
fn test_delete_sheet_rejects_unparsed_eager_drawing_relationships_atomically() {
    let mut workbook = Workbook::new();
    workbook.new_sheet("Survivor").unwrap();
    workbook
        .add_image(
            "Sheet1",
            &crate::image::ImageConfig {
                data: vec![0x89, 0x50, 0x4e, 0x47],
                format: crate::image::ImageFormat::Png,
                from_cell: "A1".to_string(),
                width_px: 1,
                height_px: 1,
            },
        )
        .unwrap();
    let base = workbook.save_to_buffer().unwrap();
    let options = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let mut opened = Workbook::open_from_buffer_with_options(&base, &options).unwrap();
    let drawing_idx = opened.worksheet_drawings[&0];
    let drawing_path = opened.drawings[drawing_idx].0.clone();
    let rels_path = relationship_part_path(&drawing_path);
    opened.drawing_rels.remove(&drawing_idx);
    opened
        .raw_graph_parts
        .insert(rels_path.clone(), b"<Relationships><Relationship".to_vec());
    let before = opened.save_to_buffer().unwrap();

    let error = opened.delete_sheet("Sheet1").unwrap_err();

    assert!(matches!(error, Error::InvalidArgument(_)));
    assert_eq!(opened.sheet_names(), vec!["Sheet1", "Survivor"]);
    assert_eq!(opened.save_to_buffer().unwrap(), before);
    assert_eq!(
        zip_part(&before, &rels_path),
        b"<Relationships><Relationship"
    );
}

#[test]
fn test_delete_graph_free_sheet_ignores_unrelated_deferred_drawing() {
    let mut workbook = Workbook::new();
    workbook.new_sheet("Survivor").unwrap();
    let original = workbook.save_to_buffer().unwrap();
    let options = OpenOptions::new().read_mode(ReadMode::Lazy);
    let mut lazy = Workbook::open_from_buffer_with_options(&original, &options).unwrap();
    let drawing_path = "xl/drawings/drawing99.xml";
    let raw_drawing = b"<xdr:wsDr><opaque></xdr:wsDr>".to_vec();
    assert!(lazy
        .deferred_parts
        .insert(drawing_path.to_string(), raw_drawing.clone()));

    lazy.delete_sheet("Sheet1").unwrap();
    let saved = lazy.save_to_buffer().unwrap();

    assert_eq!(lazy.sheet_names(), vec!["Survivor"]);
    assert_eq!(zip_part(&saved, drawing_path), raw_drawing);
}

#[test]
fn test_delete_graph_free_sheet_preserves_opaque_survivor_graph_closure() {
    let mut workbook = Workbook::new();
    workbook.new_sheet("Survivor").unwrap();
    workbook
        .add_image(
            "Survivor",
            &crate::image::ImageConfig {
                data: vec![0x89, 0x50, 0x4e, 0x47],
                format: crate::image::ImageFormat::Png,
                from_cell: "A1".to_string(),
                width_px: 1,
                height_px: 1,
            },
        )
        .unwrap();
    let original = workbook.save_to_buffer().unwrap();
    let options = OpenOptions::new().read_mode(ReadMode::Lazy);
    let mut lazy = Workbook::open_from_buffer_with_options(&original, &options).unwrap();
    let sheet_path = lazy.sheet_part_path(1);
    let drawing_path = lazy
        .worksheet_rels
        .get(&1)
        .unwrap()
        .relationships
        .iter()
        .find(|relationship| relationship.rel_type == rel_types::DRAWING)
        .map(|relationship| resolve_relationship_target(&sheet_path, &relationship.target))
        .unwrap();
    let drawing_rels_path = relationship_part_path(&drawing_path);
    let drawing_rels = super::io::xml_from_reader::<_, Relationships>(
        lazy.deferred_parts
            .get_path(AuxCategory::DrawingRels, &drawing_rels_path)
            .unwrap(),
    )
    .unwrap();
    let image_path = drawing_rels
        .relationships
        .iter()
        .find(|relationship| relationship.rel_type == rel_types::IMAGE)
        .map(|relationship| resolve_relationship_target(&drawing_path, &relationship.target))
        .unwrap();
    let raw_drawing = b"<xdr:wsDr><opaque></xdr:wsDr>".to_vec();
    lazy.deferred_parts
        .remove_path(AuxCategory::Drawings, &drawing_path);
    assert!(lazy
        .deferred_parts
        .insert(drawing_path.clone(), raw_drawing.clone()));
    let raw_sheet_rels = zip_part(&original, &relationship_part_path(&sheet_path));
    let raw_drawing_rels = zip_part(&original, &drawing_rels_path);
    let raw_image = zip_part(&original, &image_path);

    lazy.delete_sheet("Sheet1").unwrap();
    let saved = lazy.save_to_buffer().unwrap();

    assert_eq!(lazy.sheet_names(), vec!["Survivor"]);
    assert_eq!(zip_part(&saved, &drawing_path), raw_drawing);
    assert_eq!(zip_part(&saved, &drawing_rels_path), raw_drawing_rels);
    assert_eq!(zip_part(&saved, &image_path), raw_image);
    assert_eq!(
        zip_part(&saved, "xl/worksheets/_rels/sheet2.xml.rels"),
        raw_sheet_rels
    );
    assert_eq!(zip_entry_count(&saved, &drawing_path), 1);
    assert_package_integrity(&saved);
}

#[test]
fn test_structural_edit_reference_overflow_leaves_workbook_unchanged() {
    let mut wb = Workbook::new();
    wb.set_cell_formula("Sheet1", "A1", "XFD1").unwrap();
    wb.set_auto_filter("Sheet1", "XFC1:XFD1").unwrap();

    let error = wb.insert_cols("Sheet1", "A", 2).unwrap_err();
    assert!(matches!(error, Error::InvalidColumnNumber(_)));
    match wb.get_cell_value("Sheet1", "A1").unwrap() {
        CellValue::Formula { expr, .. } => assert_eq!(expr, "XFD1"),
        value => panic!("expected formula, got {value:?}"),
    }
    assert_eq!(
        wb.worksheet_ref("Sheet1")
            .unwrap()
            .auto_filter
            .as_ref()
            .unwrap()
            .reference,
        "XFC1:XFD1"
    );
}

#[test]
fn test_workbook_remove_row() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "first").unwrap();
    wb.set_cell_value("Sheet1", "A2", "second").unwrap();
    wb.set_cell_value("Sheet1", "A3", "third").unwrap();
    wb.remove_row("Sheet1", 2).unwrap();

    assert_eq!(
        wb.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("first".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", "A2").unwrap(),
        CellValue::String("third".to_string())
    );
}

#[test]
fn test_workbook_duplicate_row() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "original").unwrap();
    wb.duplicate_row("Sheet1", 1).unwrap();

    assert_eq!(
        wb.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("original".to_string())
    );
    // The duplicated row at row 2 has the same SST index.
    assert_eq!(
        wb.get_cell_value("Sheet1", "A2").unwrap(),
        CellValue::String("original".to_string())
    );
}

#[test]
fn test_duplicate_row_adjusts_only_relative_formula_rows() {
    let mut wb = Workbook::new();
    wb.new_sheet("Other").unwrap();
    wb.set_cell_formula("Sheet1", "B1", "A1+$A$1+Other!A1+Other!A2+Other!$A$1")
        .unwrap();

    wb.duplicate_row("Sheet1", 1).unwrap();

    match wb.get_cell_value("Sheet1", "B2").unwrap() {
        CellValue::Formula { expr, .. } => {
            assert_eq!(expr, "A2+$A$1+Other!A2+Other!A3+Other!$A$1");
        }
        value => panic!("expected formula, got {value:?}"),
    }
}

#[test]
fn test_duplicate_row_shifts_existing_merge_and_hyperlink_once() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "source").unwrap();
    wb.merge_cells("Sheet1", "C3", "D3").unwrap();
    wb.set_cell_hyperlink(
        "Sheet1",
        "A3",
        crate::hyperlink::HyperlinkType::Internal("Sheet1!B3".into()),
        None,
        None,
    )
    .unwrap();

    wb.duplicate_row("Sheet1", 1).unwrap();

    assert_eq!(wb.get_merge_cells("Sheet1").unwrap(), vec!["C4:D4"]);
    let hyperlink = wb.get_cell_hyperlink("Sheet1", "A4").unwrap().unwrap();
    assert_eq!(
        hyperlink.link_type,
        crate::hyperlink::HyperlinkType::Internal("Sheet1!B4".into())
    );
}

#[test]
fn test_duplicate_row_formula_overflow_becomes_ref_error() {
    let mut wb = Workbook::new();
    wb.new_sheet("Other").unwrap();
    wb.set_cell_formula("Sheet1", "A1", "Other!A1048576")
        .unwrap();

    wb.duplicate_row("Sheet1", 1).unwrap();
    for (cell, expected) in [("A1", "Other!A1048576"), ("A2", "Other!#REF!")] {
        match wb.get_cell_value("Sheet1", cell).unwrap() {
            CellValue::Formula { expr, .. } => assert_eq!(expr, expected),
            value => panic!("expected formula, got {value:?}"),
        }
    }
}

#[test]
fn duplicate_row_expands_shared_formula_copies_from_master() {
    let mut wb = Workbook::new();
    wb.set_cell_formula("Sheet1", "B1", "A1*2").unwrap();
    wb.set_cell_formula("Sheet1", "B2", "A2*2").unwrap();
    {
        let ws = wb.worksheet_mut("Sheet1").unwrap();
        let master = ws.sheet_data.rows[0].cells[0].f.as_mut().unwrap();
        master.t = Some("shared".into());
        master.reference = Some("B1:B2".into());
        master.si = Some(0);
        let child = ws.sheet_data.rows[1].cells[0].f.as_mut().unwrap();
        child.t = Some("shared".into());
        child.si = Some(0);
        child.value = None;
    }

    wb.duplicate_row("Sheet1", 2).unwrap();
    wb.duplicate_row("Sheet1", 1).unwrap();

    let ws = wb.worksheet_ref("Sheet1").unwrap();
    let formula_at = |row: u32| {
        ws.sheet_data
            .rows
            .iter()
            .find(|candidate| candidate.r == row)
            .unwrap()
            .cells[0]
            .f
            .clone()
            .unwrap()
    };
    let master_copy = formula_at(2);
    assert_eq!(master_copy.value.as_deref(), Some("A2*2"));
    assert_eq!(
        (master_copy.t, master_copy.si, master_copy.reference),
        (None, None, None)
    );
    let child_copy = formula_at(4);
    assert_eq!(child_copy.value.as_deref(), Some("A4*2"));
    assert_eq!((child_copy.t, child_copy.si), (None, None));
    let master = formula_at(1);
    assert_eq!(master.value.as_deref(), Some("A1*2"));
    assert_eq!((master.t, master.si, master.reference), (None, None, None));
}

#[test]
fn duplicate_row_moves_array_formula_range_with_copy() {
    let mut wb = Workbook::new();
    wb.set_cell_formula("Sheet1", "B3", "SUM(A3:A4)").unwrap();
    {
        let ws = wb.worksheet_mut("Sheet1").unwrap();
        let formula = ws.sheet_data.rows[0].cells[0].f.as_mut().unwrap();
        formula.t = Some("array".into());
        formula.reference = Some("B3".into());
    }

    wb.duplicate_row("Sheet1", 3).unwrap();

    let ws = wb.worksheet_ref("Sheet1").unwrap();
    let copy = ws.sheet_data.rows[1].cells[0].f.clone().unwrap();
    assert_eq!(copy.t.as_deref(), Some("array"));
    assert_eq!(copy.reference.as_deref(), Some("B4"));
    assert_eq!(copy.value.as_deref(), Some("SUM(A4:A5)"));
    let source = ws.sheet_data.rows[0].cells[0].f.clone().unwrap();
    assert_eq!(source.reference.as_deref(), Some("B3"));
    assert_eq!(source.value.as_deref(), Some("SUM(A3:A5)"));
}

#[test]
fn column_edits_shift_and_drop_column_page_breaks() {
    let mut wb = Workbook::new();
    wb.worksheet_mut("Sheet1").unwrap().col_breaks = Some(sheetkit_xml::worksheet::RowBreaks {
        count: Some(2),
        manual_break_count: Some(2),
        brk: vec![
            sheetkit_xml::worksheet::Break {
                id: 2,
                max: None,
                man: Some(true),
                ..Default::default()
            },
            sheetkit_xml::worksheet::Break {
                id: 5,
                max: None,
                man: Some(true),
                ..Default::default()
            },
        ],
    });

    wb.insert_cols("Sheet1", "A", 2).unwrap();
    wb.remove_col("Sheet1", "E").unwrap();

    let breaks = wb
        .worksheet_ref("Sheet1")
        .unwrap()
        .col_breaks
        .clone()
        .unwrap();
    assert_eq!(
        breaks.brk.iter().map(|brk| brk.id).collect::<Vec<_>>(),
        vec![6]
    );
    assert_eq!(
        (breaks.count, breaks.manual_break_count),
        (Some(1), Some(1))
    );
    assert!(wb.worksheet_ref("Sheet1").unwrap().row_breaks.is_none());
}

/// Two sheets whose column A shares the formula `text` in two rows.
fn shared_formula_workbook(text: &str) -> Workbook {
    let mut wb = Workbook::new();
    wb.new_sheet("Other").unwrap();
    for sheet in ["Sheet1", "Other"] {
        for cell in ["A1", "A2"] {
            wb.set_cell_formula(sheet, cell, text).unwrap();
        }
        let rows = &mut wb.worksheet_mut(sheet).unwrap().sheet_data.rows;
        for (index, row) in rows.iter_mut().enumerate() {
            let formula = row.cells[0].f.as_mut().unwrap();
            formula.t = Some("shared".into());
            formula.si = Some(0);
            formula.value = formula.value.take().filter(|_| index == 0);
        }
    }
    wb
}

#[test]
fn shared_formula_index_is_kept_until_the_sheet_changes() {
    use std::sync::Arc;

    let mut wb = shared_formula_workbook("B1");
    let text = |wb: &Workbook| {
        let index = wb.shared_formula_index(0).unwrap();
        crate::formula::shared::follower_text(&index, 0, 1, 2).unwrap()
    };
    let first = wb.shared_formula_index(0).unwrap();
    assert!(Arc::ptr_eq(&first, &wb.shared_formula_index(0).unwrap()));
    wb.set_cell_value("Other", "C1", 1.0).unwrap();
    assert!(Arc::ptr_eq(&first, &wb.shared_formula_index(0).unwrap()));
    assert_eq!(text(&wb).as_deref(), Some("B2"));

    wb.set_cell_value("Sheet1", "A1", 1.0).unwrap();
    assert_eq!(text(&wb), None);

    // A deleted sheet does not leave its formulas to the one that takes its
    // position.
    assert!(!wb.shared_formula_index(1).unwrap().names_a_sheet());
    wb.delete_sheet("Sheet1").unwrap();
    assert_eq!(text(&wb).as_deref(), Some("B2"));
}

#[test]
fn structural_edit_over_the_formula_budget_changes_no_sheet() {
    let mut wb = shared_formula_workbook("Sheet1!B1");
    let is_shared = |wb: &Workbook, sheet: usize| {
        let ws = wb.worksheet_ref_by_index(sheet).unwrap();
        ws.sheet_data.rows[1].cells[0].f.as_ref().unwrap().si == Some(0)
    };
    // Each sheet has one follower, and the budget covers the first alone.
    wb.limits.formula.operation_input_bytes = 10;
    wb.sheet_dirty = vec![false; 2];
    let error = wb.insert_rows("Sheet1", 1, 1).unwrap_err();
    assert!(matches!(error, Error::ResourceLimitExceeded(_)), "{error}");
    assert!(is_shared(&wb, 0) && is_shared(&wb, 1));
    assert_eq!(wb.sheet_dirty, [false, false]);

    wb.limits.formula.operation_input_bytes = 18;
    wb.insert_rows("Sheet1", 1, 1).unwrap();
    assert!(!is_shared(&wb, 0) && !is_shared(&wb, 1));
}

#[test]
fn insert_rows_rejects_comment_pushed_off_grid_without_mutation() {
    let mut wb = Workbook::new();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "A1048576".into(),
            author: "Author".into(),
            text: "edge".into(),
        },
    )
    .unwrap();
    wb.set_cell_formula("Sheet1", "B1", "A2").unwrap();

    let error = wb.insert_rows("Sheet1", 1, 1).unwrap_err();
    assert!(matches!(error, Error::InvalidRowNumber(1_048_577)));
    match wb.get_cell_value("Sheet1", "B1").unwrap() {
        CellValue::Formula { expr, .. } => assert_eq!(expr, "A2"),
        value => panic!("expected formula, got {value:?}"),
    }
    assert_eq!(wb.get_comments("Sheet1").unwrap()[0].cell, "A1048576");
}

#[test]
fn test_workbook_set_and_get_row_height() {
    let mut wb = Workbook::new();
    wb.set_row_height("Sheet1", 3, 25.0).unwrap();
    assert_eq!(wb.get_row_height("Sheet1", 3).unwrap(), Some(25.0));
}

#[test]
fn test_workbook_set_row_visible() {
    let mut wb = Workbook::new();
    wb.set_row_visible("Sheet1", 1, false).unwrap();
    assert!(!wb.get_row_visible("Sheet1", 1).unwrap());
    assert!(wb.get_row_visible("Sheet1", 2).unwrap());
    wb.set_row_visible("Sheet1", 1, true).unwrap();
    assert!(wb.get_row_visible("Sheet1", 1).unwrap());
}

#[test]
fn test_workbook_set_and_get_col_width() {
    let mut wb = Workbook::new();
    wb.set_col_width("Sheet1", "A", 18.0).unwrap();
    assert_eq!(wb.get_col_width("Sheet1", "A").unwrap(), Some(18.0));
}

#[test]
fn test_workbook_set_col_visible() {
    let mut wb = Workbook::new();
    wb.set_col_visible("Sheet1", "B", false).unwrap();
    assert!(!wb.get_col_visible("Sheet1", "B").unwrap());
    assert!(wb.get_col_visible("Sheet1", "C").unwrap());
    wb.set_col_visible("Sheet1", "B", true).unwrap();
    assert!(wb.get_col_visible("Sheet1", "B").unwrap());
}

#[test]
fn test_workbook_insert_cols() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "a").unwrap();
    wb.set_cell_value("Sheet1", "B1", "b").unwrap();
    wb.insert_cols("Sheet1", "B", 1).unwrap();

    assert_eq!(
        wb.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("a".to_string())
    );
    assert_eq!(wb.get_cell_value("Sheet1", "B1").unwrap(), CellValue::Empty);
    assert_eq!(
        wb.get_cell_value("Sheet1", "C1").unwrap(),
        CellValue::String("b".to_string())
    );
}

#[test]
fn test_workbook_insert_cols_updates_formula_and_ranges() {
    let mut wb = Workbook::new();
    wb.set_cell_value(
        "Sheet1",
        "D1",
        CellValue::Formula {
            expr: "SUM(A1:B1)".to_string(),
            result: None,
        },
    )
    .unwrap();
    wb.add_data_validation(
        "Sheet1",
        &crate::validation::DataValidationConfig::whole_number("B2:C3", 1, 9),
    )
    .unwrap();
    wb.set_auto_filter("Sheet1", "A1:C10").unwrap();
    wb.merge_cells("Sheet1", "B3", "C4").unwrap();

    wb.insert_cols("Sheet1", "B", 2).unwrap();

    match wb.get_cell_value("Sheet1", "F1").unwrap() {
        CellValue::Formula { expr, .. } => assert_eq!(expr, "SUM(A1:D1)"),
        other => panic!("expected formula, got {other:?}"),
    }

    let validations = wb.get_data_validations("Sheet1").unwrap();
    assert_eq!(validations.len(), 1);
    assert_eq!(validations[0].sqref, "D2:E3");

    let merges = wb.get_merge_cells("Sheet1").unwrap();
    assert_eq!(merges, vec!["D3:E4".to_string()]);

    let ws = wb.worksheet_ref("Sheet1").unwrap();
    assert_eq!(ws.auto_filter.as_ref().unwrap().reference, "A1:E10");
}

#[test]
fn test_workbook_remove_col() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "a").unwrap();
    wb.set_cell_value("Sheet1", "B1", "b").unwrap();
    wb.set_cell_value("Sheet1", "C1", "c").unwrap();
    wb.remove_col("Sheet1", "B").unwrap();

    assert_eq!(
        wb.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("a".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", "B1").unwrap(),
        CellValue::String("c".to_string())
    );
}

#[test]
fn test_new_stream_writer_validates_name() {
    let wb = Workbook::new();
    let result = wb.new_stream_writer("Bad[Name");
    assert!(result.is_err());
    assert!(matches!(result.unwrap_err(), Error::InvalidSheetName(_)));
}

#[test]
fn test_new_stream_writer_rejects_duplicate() {
    let wb = Workbook::new();
    let result = wb.new_stream_writer("Sheet1");
    assert!(result.is_err());
    assert!(matches!(
        result.unwrap_err(),
        Error::SheetAlreadyExists { .. }
    ));
}

#[test]
fn test_new_stream_writer_valid_name() {
    let wb = Workbook::new();
    let sw = wb.new_stream_writer("StreamSheet").unwrap();
    assert_eq!(sw.sheet_name(), "StreamSheet");
}

#[test]
fn test_apply_stream_writer_adds_sheet() {
    let mut wb = Workbook::new();
    let mut sw = wb.new_stream_writer("StreamSheet").unwrap();
    sw.write_row(1, &[CellValue::from("Hello"), CellValue::from(42)])
        .unwrap();
    let idx = wb.apply_stream_writer(sw).unwrap();
    assert_eq!(idx, 1);
    assert_eq!(wb.sheet_names(), vec!["Sheet1", "StreamSheet"]);
}

#[test]
fn test_apply_stream_writer_uses_inline_strings() {
    // Streamed sheets use inline strings, not the shared string table.
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "Existing").unwrap();
    let sst_before = wb.sst_runtime.len();

    let mut sw = wb.new_stream_writer("StreamSheet").unwrap();
    sw.write_row(1, &[CellValue::from("New"), CellValue::from("Existing")])
        .unwrap();
    wb.apply_stream_writer(sw).unwrap();

    // SST should not grow because streamed sheets use inline strings.
    assert_eq!(wb.sst_runtime.len(), sst_before);
}

#[test]
fn test_stream_writer_save_and_reopen() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("stream_test.xlsx");

    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "Normal").unwrap();

    let mut sw = wb.new_stream_writer("Streamed").unwrap();
    sw.write_row(1, &[CellValue::from("Name"), CellValue::from("Value")])
        .unwrap();
    sw.write_row(2, &[CellValue::from("Alice"), CellValue::from(100)])
        .unwrap();
    sw.write_row(3, &[CellValue::from("Bob"), CellValue::from(200)])
        .unwrap();
    wb.apply_stream_writer(sw).unwrap();

    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(wb2.sheet_names(), vec!["Sheet1", "Streamed"]);
    assert_eq!(
        wb2.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("Normal".to_string())
    );
    assert_eq!(
        wb2.get_cell_value("Streamed", "A1").unwrap(),
        CellValue::String("Name".to_string())
    );
    assert_eq!(
        wb2.get_cell_value("Streamed", "B2").unwrap(),
        CellValue::Number(100.0)
    );
    assert_eq!(
        wb2.get_cell_value("Streamed", "A3").unwrap(),
        CellValue::String("Bob".to_string())
    );
}

#[test]
fn test_workbook_get_rows_empty_sheet() {
    let wb = Workbook::new();
    let rows = wb.get_rows("Sheet1").unwrap();
    assert!(rows.is_empty());
}

#[test]
fn test_workbook_get_rows_with_data() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "Name").unwrap();
    wb.set_cell_value("Sheet1", "B1", 42.0).unwrap();
    wb.set_cell_value("Sheet1", "A2", "Alice").unwrap();
    wb.set_cell_value("Sheet1", "B2", true).unwrap();

    let rows = wb.get_rows("Sheet1").unwrap();
    assert_eq!(rows.len(), 2);
    assert_eq!(rows[0].0, 1);
    assert_eq!(rows[0].1.len(), 2);
    assert_eq!(rows[0].1[0].0, 1);
    assert_eq!(rows[0].1[0].1, CellValue::String("Name".to_string()));
    assert_eq!(rows[0].1[1].0, 2);
    assert_eq!(rows[0].1[1].1, CellValue::Number(42.0));
    assert_eq!(rows[1].0, 2);
    assert_eq!(rows[1].1[0].1, CellValue::String("Alice".to_string()));
    assert_eq!(rows[1].1[1].1, CellValue::Bool(true));
}

#[test]
fn test_workbook_get_cols_empty_sheet() {
    let wb = Workbook::new();
    let cols = wb.get_cols("Sheet1").unwrap();
    assert!(cols.is_empty());
}

#[test]
fn test_workbook_get_cols_with_data() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "Name").unwrap();
    wb.set_cell_value("Sheet1", "B1", 42.0).unwrap();
    wb.set_cell_value("Sheet1", "A2", "Alice").unwrap();
    wb.set_cell_value("Sheet1", "B2", 30.0).unwrap();

    let cols = wb.get_cols("Sheet1").unwrap();
    assert_eq!(cols.len(), 2);
    assert_eq!(cols[0].0, "A");
    assert_eq!(cols[0].1.len(), 2);
    assert_eq!(cols[0].1[0], (1, CellValue::String("Name".to_string())));
    assert_eq!(cols[0].1[1], (2, CellValue::String("Alice".to_string())));
    assert_eq!(cols[1].0, "B");
    assert_eq!(cols[1].1[0], (1, CellValue::Number(42.0)));
    assert_eq!(cols[1].1[1], (2, CellValue::Number(30.0)));
}

#[test]
fn test_workbook_get_cols_with_limits() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "first").unwrap();
    wb.set_cell_value("Sheet1", "B2", "second").unwrap();

    let exact = crate::traversal::TraversalLimits::new(2, 2, 2, 1_024).unwrap();
    assert_eq!(wb.get_cols_with_limits("Sheet1", exact).unwrap().len(), 2);

    let rejected = crate::traversal::TraversalLimits::new(1, 2, 2, 1_024).unwrap();
    assert!(matches!(
        wb.get_cols_with_limits("Sheet1", rejected),
        Err(Error::ResourceLimitExceeded(_))
    ));
}

#[test]
fn test_streamed_sheet_cells_empty_before_save() {
    // Streamed sheet data lives in a temp file, not in the WorksheetXml.
    // Reading cells before save returns Empty.
    let mut wb = Workbook::new();
    let mut sw = wb.new_stream_writer("Streamed").unwrap();
    sw.write_row(1, &[CellValue::from("Name"), CellValue::from("Age")])
        .unwrap();
    wb.apply_stream_writer(sw).unwrap();

    assert_eq!(
        wb.get_cell_value("Streamed", "A1").unwrap(),
        CellValue::Empty
    );
    assert_eq!(
        wb.get_cell_value("Streamed", "B1").unwrap(),
        CellValue::Empty
    );
}

#[test]
fn test_streamed_sheet_readable_after_save_reopen() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("stream_reopen.xlsx");

    let mut wb = Workbook::new();
    let mut sw = wb.new_stream_writer("Streamed").unwrap();
    sw.write_row(1, &[CellValue::from("Name"), CellValue::from("Age")])
        .unwrap();
    sw.write_row(2, &[CellValue::from("Alice"), CellValue::from(30)])
        .unwrap();
    wb.apply_stream_writer(sw).unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(
        wb2.get_cell_value("Streamed", "A1").unwrap(),
        CellValue::String("Name".to_string())
    );
    assert_eq!(
        wb2.get_cell_value("Streamed", "B1").unwrap(),
        CellValue::String("Age".to_string())
    );
    assert_eq!(
        wb2.get_cell_value("Streamed", "A2").unwrap(),
        CellValue::String("Alice".to_string())
    );
    assert_eq!(
        wb2.get_cell_value("Streamed", "B2").unwrap(),
        CellValue::Number(30.0)
    );
}

#[test]
fn test_workbook_get_rows_roundtrip_save_open() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "hello").unwrap();
    wb.set_cell_value("Sheet1", "B1", 99.0).unwrap();
    wb.set_cell_value("Sheet1", "A2", true).unwrap();

    let tmp = std::env::temp_dir().join("test_get_rows_roundtrip.xlsx");
    wb.save(&tmp).unwrap();

    let wb2 = Workbook::open(&tmp).unwrap();
    let rows = wb2.get_rows("Sheet1").unwrap();
    assert_eq!(rows.len(), 2);
    assert_eq!(rows[0].1[0].1, CellValue::String("hello".to_string()));
    assert_eq!(rows[0].1[1].1, CellValue::Number(99.0));
    assert_eq!(rows[1].1[0].1, CellValue::Bool(true));

    let _ = std::fs::remove_file(&tmp);
}

#[test]
fn test_stream_save_reopen_basic() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("stream_basic.xlsx");

    let mut wb = Workbook::new();
    let mut sw = wb.new_stream_writer("Optimized").unwrap();
    sw.write_row(1, &[CellValue::from("Hello"), CellValue::from(42)])
        .unwrap();
    sw.write_row(2, &[CellValue::from("World"), CellValue::from(99)])
        .unwrap();
    let idx = wb.apply_stream_writer(sw).unwrap();
    assert_eq!(idx, 1);

    wb.save(&path).unwrap();
    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(
        wb2.get_cell_value("Optimized", "A1").unwrap(),
        CellValue::String("Hello".to_string())
    );
    assert_eq!(
        wb2.get_cell_value("Optimized", "B1").unwrap(),
        CellValue::Number(42.0)
    );
    assert_eq!(
        wb2.get_cell_value("Optimized", "A2").unwrap(),
        CellValue::String("World".to_string())
    );
    assert_eq!(
        wb2.get_cell_value("Optimized", "B2").unwrap(),
        CellValue::Number(99.0)
    );
}

#[test]
fn test_stream_save_reopen_all_types() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("stream_types.xlsx");

    let mut wb = Workbook::new();
    let mut sw = wb.new_stream_writer("Types").unwrap();
    sw.write_row(
        1,
        &[
            CellValue::from("text"),
            CellValue::from(42),
            CellValue::from(2.5),
            CellValue::from(true),
            CellValue::Formula {
                expr: "SUM(B1:C1)".to_string(),
                result: None,
            },
            CellValue::Error("#N/A".to_string()),
            CellValue::Empty,
        ],
    )
    .unwrap();
    wb.apply_stream_writer(sw).unwrap();

    wb.save(&path).unwrap();
    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(
        wb2.get_cell_value("Types", "A1").unwrap(),
        CellValue::String("text".to_string())
    );
    assert_eq!(
        wb2.get_cell_value("Types", "B1").unwrap(),
        CellValue::Number(42.0)
    );
    assert_eq!(
        wb2.get_cell_value("Types", "D1").unwrap(),
        CellValue::Bool(true)
    );
    match wb2.get_cell_value("Types", "E1").unwrap() {
        CellValue::Formula { expr, .. } => assert_eq!(expr, "SUM(B1:C1)"),
        other => panic!("expected formula, got {other:?}"),
    }
    assert_eq!(
        wb2.get_cell_value("Types", "F1").unwrap(),
        CellValue::Error("#N/A".to_string())
    );
    assert_eq!(wb2.get_cell_value("Types", "G1").unwrap(), CellValue::Empty);
}

#[test]
fn test_apply_stream_optimized_save_reopen() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("stream_optimized.xlsx");

    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "Normal").unwrap();

    let mut sw = wb.new_stream_writer("Fast").unwrap();
    sw.write_row(1, &[CellValue::from("Name"), CellValue::from("Value")])
        .unwrap();
    sw.write_row(2, &[CellValue::from("Alice"), CellValue::from(100)])
        .unwrap();
    sw.write_row(3, &[CellValue::from("Bob"), CellValue::from(200)])
        .unwrap();
    wb.apply_stream_writer(sw).unwrap();

    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(wb2.sheet_names(), vec!["Sheet1", "Fast"]);
    assert_eq!(
        wb2.get_cell_value("Fast", "A1").unwrap(),
        CellValue::String("Name".to_string())
    );
    assert_eq!(
        wb2.get_cell_value("Fast", "B2").unwrap(),
        CellValue::Number(100.0)
    );
    assert_eq!(
        wb2.get_cell_value("Fast", "A3").unwrap(),
        CellValue::String("Bob".to_string())
    );
}

#[test]
fn test_stream_freeze_panes_roundtrip() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("stream_freeze.xlsx");

    let mut wb = Workbook::new();
    let mut sw = wb.new_stream_writer("FreezeSheet").unwrap();
    sw.set_freeze_panes("B3").unwrap();
    sw.write_row(1, &[CellValue::from("A"), CellValue::from("B")])
        .unwrap();
    sw.write_row(2, &[CellValue::from("C"), CellValue::from("D")])
        .unwrap();
    wb.apply_stream_writer(sw).unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(
        wb2.get_panes("FreezeSheet").unwrap(),
        Some("B3".to_string())
    );
    assert_eq!(
        wb2.get_cell_value("FreezeSheet", "A1").unwrap(),
        CellValue::String("A".to_string())
    );
}

#[test]
fn test_stream_merge_cells_roundtrip() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("stream_merge.xlsx");

    let mut wb = Workbook::new();
    let mut sw = wb.new_stream_writer("MergeSheet").unwrap();
    sw.add_merge_cell("A1:C1").unwrap();
    sw.add_merge_cell("A3:B4").unwrap();
    sw.write_row(1, &[CellValue::from("Header")]).unwrap();
    sw.write_row(2, &[CellValue::from("Data")]).unwrap();
    wb.apply_stream_writer(sw).unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let merges = wb2.get_merge_cells("MergeSheet").unwrap();
    assert!(merges.contains(&"A1:C1".to_string()));
    assert!(merges.contains(&"A3:B4".to_string()));
    assert_eq!(
        wb2.get_cell_value("MergeSheet", "A1").unwrap(),
        CellValue::String("Header".to_string())
    );
}

#[test]
fn test_stream_col_widths_roundtrip() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("stream_colw.xlsx");

    let mut wb = Workbook::new();
    let mut sw = wb.new_stream_writer("ColSheet").unwrap();
    sw.set_col_width(1, 25.0).unwrap();
    sw.set_col_width(2, 12.5).unwrap();
    sw.write_row(1, &[CellValue::from("Wide"), CellValue::from("Narrow")])
        .unwrap();
    wb.apply_stream_writer(sw).unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let w1 = wb2.get_col_width("ColSheet", "A").unwrap().unwrap();
    let w2 = wb2.get_col_width("ColSheet", "B").unwrap().unwrap();
    assert!((w1 - 25.0).abs() < 0.01);
    assert!((w2 - 12.5).abs() < 0.01);
}

#[test]
fn test_stream_multiple_sheets() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("stream_multi.xlsx");

    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "Normal").unwrap();

    let mut sw1 = wb.new_stream_writer("Stream1").unwrap();
    sw1.write_row(1, &[CellValue::from("S1R1")]).unwrap();
    sw1.write_row(2, &[CellValue::from("S1R2")]).unwrap();
    wb.apply_stream_writer(sw1).unwrap();

    let mut sw2 = wb.new_stream_writer("Stream2").unwrap();
    sw2.write_row(1, &[CellValue::from("S2R1")]).unwrap();
    wb.apply_stream_writer(sw2).unwrap();

    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(wb2.sheet_names(), vec!["Sheet1", "Stream1", "Stream2"]);
    assert_eq!(
        wb2.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("Normal".to_string())
    );
    assert_eq!(
        wb2.get_cell_value("Stream1", "A1").unwrap(),
        CellValue::String("S1R1".to_string())
    );
    assert_eq!(
        wb2.get_cell_value("Stream1", "A2").unwrap(),
        CellValue::String("S1R2".to_string())
    );
    assert_eq!(
        wb2.get_cell_value("Stream2", "A1").unwrap(),
        CellValue::String("S2R1".to_string())
    );
}

#[test]
fn test_stream_delete_sheet() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("stream_delete.xlsx");

    let mut wb = Workbook::new();
    let mut sw = wb.new_stream_writer("ToDelete").unwrap();
    sw.write_row(1, &[CellValue::from("Gone")]).unwrap();
    wb.apply_stream_writer(sw).unwrap();

    let mut sw2 = wb.new_stream_writer("Kept").unwrap();
    sw2.write_row(1, &[CellValue::from("Stays")]).unwrap();
    wb.apply_stream_writer(sw2).unwrap();

    wb.delete_sheet("ToDelete").unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(wb2.sheet_names(), vec!["Sheet1", "Kept"]);
    assert_eq!(
        wb2.get_cell_value("Kept", "A1").unwrap(),
        CellValue::String("Stays".to_string())
    );
}

#[test]
fn test_stream_combined_features_roundtrip() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("stream_combined.xlsx");

    let mut wb = Workbook::new();
    let mut sw = wb.new_stream_writer("Combined").unwrap();
    sw.set_freeze_panes("A2").unwrap();
    sw.set_col_width(1, 30.0).unwrap();
    sw.set_col_width_range(2, 3, 15.0).unwrap();
    sw.add_merge_cell("B1:C1").unwrap();
    sw.write_row(
        1,
        &[
            CellValue::from("Name"),
            CellValue::from("Merged Header"),
            CellValue::Empty,
        ],
    )
    .unwrap();
    sw.write_row(
        2,
        &[
            CellValue::from("Alice"),
            CellValue::from(100),
            CellValue::from(true),
        ],
    )
    .unwrap();
    wb.apply_stream_writer(sw).unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(wb2.get_panes("Combined").unwrap(), Some("A2".to_string()));
    let merges = wb2.get_merge_cells("Combined").unwrap();
    assert!(merges.contains(&"B1:C1".to_string()));
    let w1 = wb2.get_col_width("Combined", "A").unwrap().unwrap();
    assert!((w1 - 30.0).abs() < 0.01);
    assert_eq!(
        wb2.get_cell_value("Combined", "A1").unwrap(),
        CellValue::String("Name".to_string())
    );
    assert_eq!(
        wb2.get_cell_value("Combined", "B2").unwrap(),
        CellValue::Number(100.0)
    );
    assert_eq!(
        wb2.get_cell_value("Combined", "C2").unwrap(),
        CellValue::Bool(true)
    );
}

// --- Regression tests for P1 bugs ---

#[test]
fn test_stream_formula_result_types_roundtrip() {
    // Regression: formula cached results must preserve their type via the
    // cell t attribute (t="str", t="b", t="e"). Without it, string results
    // are dropped and bool results are decoded as Number(1.0).
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("stream_formula_types.xlsx");

    let mut wb = Workbook::new();
    let mut sw = wb.new_stream_writer("Formulas").unwrap();
    sw.write_row(
        1,
        &[
            CellValue::Formula {
                expr: "A2&B2".to_string(),
                result: Some(Box::new(CellValue::String("hello".to_string()))),
            },
            CellValue::Formula {
                expr: "A2>0".to_string(),
                result: Some(Box::new(CellValue::Bool(true))),
            },
            CellValue::Formula {
                expr: "1/0".to_string(),
                result: Some(Box::new(CellValue::Error("#DIV/0!".to_string()))),
            },
            CellValue::Formula {
                expr: "SUM(A2:A10)".to_string(),
                result: Some(Box::new(CellValue::Number(55.0))),
            },
        ],
    )
    .unwrap();
    wb.apply_stream_writer(sw).unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    // String result
    assert_eq!(
        wb2.get_cell_value("Formulas", "A1").unwrap(),
        CellValue::Formula {
            expr: "A2&B2".to_string(),
            result: Some(Box::new(CellValue::String("hello".to_string()))),
        }
    );
    // Bool result
    assert_eq!(
        wb2.get_cell_value("Formulas", "B1").unwrap(),
        CellValue::Formula {
            expr: "A2>0".to_string(),
            result: Some(Box::new(CellValue::Bool(true))),
        }
    );
    // Error result
    assert_eq!(
        wb2.get_cell_value("Formulas", "C1").unwrap(),
        CellValue::Formula {
            expr: "1/0".to_string(),
            result: Some(Box::new(CellValue::Error("#DIV/0!".to_string()))),
        }
    );
    // Numeric result
    assert_eq!(
        wb2.get_cell_value("Formulas", "D1").unwrap(),
        CellValue::Formula {
            expr: "SUM(A2:A10)".to_string(),
            result: Some(Box::new(CellValue::Number(55.0))),
        }
    );
}

#[test]
fn test_stream_edit_after_apply_is_rejected_without_losing_rows() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("stream_edit_after.xlsx");

    let mut wb = Workbook::new();
    let mut sw = wb.new_stream_writer("S").unwrap();
    sw.write_row(1, &[CellValue::from("old")]).unwrap();
    wb.apply_stream_writer(sw).unwrap();

    let error = wb.set_cell_value("S", "A1", "new").unwrap_err();
    assert!(matches!(error, Error::StreamedSheetMutation { .. }));
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(
        wb2.get_cell_value("S", "A1").unwrap(),
        CellValue::String("old".to_string())
    );
}

#[test]
fn test_stream_copy_sheet_preserves_data() {
    // Regression: copy_sheet must clone the streamed payload so both
    // source and target sheets have the streamed data on save.
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("stream_copy.xlsx");

    let mut wb = Workbook::new();
    let mut sw = wb.new_stream_writer("Src").unwrap();
    sw.write_row(1, &[CellValue::from("x")]).unwrap();
    sw.write_row(2, &[CellValue::from("y")]).unwrap();
    wb.apply_stream_writer(sw).unwrap();

    wb.copy_sheet("Src", "Dst").unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(
        wb2.get_cell_value("Src", "A1").unwrap(),
        CellValue::String("x".to_string())
    );
    assert_eq!(
        wb2.get_cell_value("Src", "A2").unwrap(),
        CellValue::String("y".to_string())
    );
    assert_eq!(
        wb2.get_cell_value("Dst", "A1").unwrap(),
        CellValue::String("x".to_string())
    );
    assert_eq!(
        wb2.get_cell_value("Dst", "A2").unwrap(),
        CellValue::String("y".to_string())
    );
}

#[test]
fn an_insertion_that_would_cut_a_merge_to_one_cell_is_refused() {
    let mut wb = Workbook::new();
    wb.merge_cells("Sheet1", "A1048575", "A1048576").unwrap();
    let error = wb.insert_rows("Sheet1", 1, 1).unwrap_err();
    assert!(
        matches!(error, Error::InvalidRowNumber(1_048_577)),
        "{error}"
    );
    let merges = wb.get_merge_cells("Sheet1").unwrap();
    assert_eq!(merges, ["A1048575:A1048576"]);
}

/// The path search as it was before [`PartNumbers`].
fn first_free_path(prefix: &str, suffix: &str, existing: &HashSet<String>) -> String {
    let paths = (1usize..).map(|number| format!("{prefix}{number}{suffix}"));
    let mut free = paths
        .filter(|path| !existing.contains(path) && !existing.contains(&path.to_ascii_lowercase()));
    free.next().unwrap()
}

#[test]
fn part_numbers_agree_with_probing_each_path() {
    use crate::test_random::{case_count, Rng};

    let names = [
        ("xl/ctrlProps/ctrlProp", ".xml"),
        ("xl/drawings/vmlDrawing", ".vml"),
        ("xl/drawings/VMLdrawing", ".vml"),
        ("xl/media/image", ".png"),
        ("xl/media/image", ".PNG"),
        ("xl/media/", ".png"),
        ("xl/data", ""),
    ];
    for seed in 0..case_count(200) {
        let rng = &mut Rng::new(seed);
        let mut occupied = HashSet::new();
        for _ in 0..rng.below(20) {
            let (prefix, suffix) = rng.pick(&names);
            let number = rng.pick(&["1", "2", "3", "4", "5", "7", "9", "01", "+3", "", "0", "x"]);
            let path = format!("{prefix}{number}{suffix}");
            occupied.insert(path.to_ascii_lowercase());
            occupied.insert(path);
        }
        let mut copies = PartCopies::new(occupied.clone());
        for step in 0..12 {
            let (prefix, suffix) = rng.pick(&names);
            let expected = first_free_path(prefix, suffix, &occupied);
            let actual = copies.allocate("source", prefix, suffix);
            assert_eq!(actual, expected, "seed {seed}, step {step}");
            occupied.insert(actual.to_ascii_lowercase());
            occupied.insert(actual);
        }
    }
}

/// A copy of a sheet with several controls reads the names in use once, and the
/// drawings of the other sheets not at all.
#[test]
fn a_sheet_copy_reads_names_and_drawings_once() {
    let mut workbook = Workbook::new();
    for row in 1..=5 {
        let control = crate::control::FormControlConfig::button(&format!("C{}", row * 3), "b");
        workbook.add_form_control("Sheet1", control).unwrap();
    }
    let bytes = workbook.save_to_buffer().unwrap();
    let mut workbook = Workbook::open_from_buffer(&bytes).unwrap();
    let mut copy = |number: usize| {
        crate::control::SEARCHED_BYTES.set(0);
        workbook
            .copy_sheet("Sheet1", &format!("Copy{number}"))
            .unwrap();
        crate::control::SEARCHED_BYTES.get()
    };
    copy(1);
    let early = copy(2);
    for number in 3..30 {
        copy(number);
    }
    let late = copy(30);
    // One longer number per shape at most.
    assert!(late <= early + 100, "{early} bytes at first, {late} later");

    let occupied = workbook.occupied_part_paths();
    let mut copies = PartCopies::new(occupied);
    let paths: Vec<String> = (0..5)
        .map(|_| copies.allocate("source", "xl/ctrlProps/ctrlProp", ".xml"))
        .collect();
    let expected: Vec<String> = (156..161)
        .map(|number| format!("xl/ctrlProps/ctrlProp{number}.xml"))
        .collect();
    assert_eq!(paths, expected);
}
