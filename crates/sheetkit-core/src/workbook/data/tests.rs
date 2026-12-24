use super::calc::{FormulaCellSlot, WorkbookCellProvider};
use super::*;
use crate::traversal::TraversalLimits;
use crate::utils::stored_error_code;
use crate::workbook::open_options::{AuxParts, OpenOptions, ReadMode};
use tempfile::TempDir;

fn make_pivot_workbook() -> Workbook {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "Name").unwrap();
    wb.set_cell_value("Sheet1", "B1", "Region").unwrap();
    wb.set_cell_value("Sheet1", "C1", "Sales").unwrap();
    wb.set_cell_value("Sheet1", "A2", "Alice").unwrap();
    wb.set_cell_value("Sheet1", "B2", "North").unwrap();
    wb.set_cell_value("Sheet1", "C2", 100.0).unwrap();
    wb.set_cell_value("Sheet1", "A3", "Bob").unwrap();
    wb.set_cell_value("Sheet1", "B3", "South").unwrap();
    wb.set_cell_value("Sheet1", "C3", 200.0).unwrap();
    wb.set_cell_value("Sheet1", "A4", "Carol").unwrap();
    wb.set_cell_value("Sheet1", "B4", "North").unwrap();
    wb.set_cell_value("Sheet1", "C4", 150.0).unwrap();
    wb
}

fn basic_pivot_config() -> PivotTableConfig {
    use crate::pivot::{AggregateFunction, PivotDataField, PivotField};
    PivotTableConfig {
        name: "PivotTable1".to_string(),
        source_sheet: "Sheet1".to_string(),
        source_range: "A1:C4".to_string(),
        target_sheet: "Sheet1".to_string(),
        target_cell: "E1".to_string(),
        rows: vec![PivotField {
            name: "Name".to_string(),
        }],
        columns: vec![],
        data: vec![PivotDataField {
            name: "Sales".to_string(),
            function: AggregateFunction::Sum,
            display_name: None,
        }],
    }
}

#[test]
fn test_pivot_target_sheet_resolution_matches_canonical_resolver() {
    for target in [
        "/xl/pivotTables/pivotTable1.xml",
        "../../xl/pivotTables/pivotTable1.xml",
        "../pivotTables/./pivotTable1.xml",
        "..\\pivotTables\\pivotTable1.xml",
        "../pivotTables/pivotTable%31.xml",
    ] {
        let mut wb = make_pivot_workbook();
        wb.add_pivot_table(&basic_pivot_config()).unwrap();
        let rel = wb
            .worksheet_rels
            .get_mut(&0)
            .unwrap()
            .relationships
            .iter_mut()
            .find(|r| r.rel_type == rel_types::PIVOT_TABLE)
            .unwrap();
        rel.target = target.to_string();
        let resolved = resolve_relationship_target(&wb.sheet_part_path(0), target);
        assert_eq!(
            wb.find_pivot_table_target_sheet_by_path(&resolved),
            Some("Sheet1".to_string()),
            "{target}"
        );
    }
}

#[test]
fn test_pivot_target_sheet_prefers_lowest_sheet_index() {
    let mut wb = make_pivot_workbook();
    for name in ["Second", "Third", "Fourth"] {
        wb.new_sheet(name).unwrap();
    }
    wb.add_pivot_table(&basic_pivot_config()).unwrap();
    let rel = wb.worksheet_rels[&0]
        .relationships
        .iter()
        .find(|r| r.rel_type == rel_types::PIVOT_TABLE)
        .unwrap()
        .clone();
    for sheet_idx in 1..4 {
        wb.worksheet_rels
            .entry(sheet_idx)
            .or_insert_with(crate::workbook_paths::default_relationships)
            .relationships
            .push(rel.clone());
    }
    for _ in 0..8 {
        assert_eq!(
            wb.find_pivot_table_target_sheet_by_path("xl/pivotTables/pivotTable1.xml"),
            Some("Sheet1".to_string())
        );
    }
}

#[test]
fn test_add_pivot_table_basic() {
    let mut wb = make_pivot_workbook();
    let config = basic_pivot_config();
    wb.add_pivot_table(&config).unwrap();

    assert_eq!(wb.pivot_tables.len(), 1);
    assert_eq!(wb.pivot_cache_defs.len(), 1);
    assert_eq!(wb.pivot_cache_records.len(), 1);
    assert_eq!(wb.pivot_tables[0].1.name, "PivotTable1");
    assert_eq!(wb.pivot_tables[0].1.cache_id, 0);
}

#[test]
fn test_add_pivot_table_with_columns() {
    use crate::pivot::{AggregateFunction, PivotDataField, PivotField};
    let mut wb = make_pivot_workbook();
    let config = PivotTableConfig {
        name: "PT2".to_string(),
        source_sheet: "Sheet1".to_string(),
        source_range: "A1:C4".to_string(),
        target_sheet: "Sheet1".to_string(),
        target_cell: "E1".to_string(),
        rows: vec![PivotField {
            name: "Name".to_string(),
        }],
        columns: vec![PivotField {
            name: "Region".to_string(),
        }],
        data: vec![PivotDataField {
            name: "Sales".to_string(),
            function: AggregateFunction::Average,
            display_name: Some("Avg Sales".to_string()),
        }],
    };
    wb.add_pivot_table(&config).unwrap();

    let pt = &wb.pivot_tables[0].1;
    assert!(pt.row_fields.is_some());
    assert!(pt.col_fields.is_some());
    assert!(pt.data_fields.is_some());
}

#[test]
fn test_add_pivot_table_source_sheet_not_found() {
    use crate::pivot::{AggregateFunction, PivotDataField, PivotField};
    let mut wb = Workbook::new();
    let config = PivotTableConfig {
        name: "PT".to_string(),
        source_sheet: "NonExistent".to_string(),
        source_range: "A1:B2".to_string(),
        target_sheet: "Sheet1".to_string(),
        target_cell: "A1".to_string(),
        rows: vec![PivotField {
            name: "Col1".to_string(),
        }],
        columns: vec![],
        data: vec![PivotDataField {
            name: "Col2".to_string(),
            function: AggregateFunction::Sum,
            display_name: None,
        }],
    };
    let result = wb.add_pivot_table(&config);
    assert!(result.is_err());
    assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
}

#[test]
fn test_add_pivot_table_target_sheet_not_found() {
    use crate::pivot::{AggregateFunction, PivotDataField, PivotField};
    let mut wb = make_pivot_workbook();
    let config = PivotTableConfig {
        name: "PT".to_string(),
        source_sheet: "Sheet1".to_string(),
        source_range: "A1:C4".to_string(),
        target_sheet: "Report".to_string(),
        target_cell: "A1".to_string(),
        rows: vec![PivotField {
            name: "Name".to_string(),
        }],
        columns: vec![],
        data: vec![PivotDataField {
            name: "Sales".to_string(),
            function: AggregateFunction::Sum,
            display_name: None,
        }],
    };
    let result = wb.add_pivot_table(&config);
    assert!(result.is_err());
    assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
}

#[test]
fn test_add_pivot_table_duplicate_name() {
    let mut wb = make_pivot_workbook();
    let config = basic_pivot_config();
    wb.add_pivot_table(&config).unwrap();

    let result = wb.add_pivot_table(&config);
    assert!(result.is_err());
    assert!(matches!(
        result.unwrap_err(),
        Error::PivotTableAlreadyExists { .. }
    ));
}

#[test]
fn test_get_pivot_tables_empty() {
    let wb = Workbook::new();
    let pts = wb.get_pivot_tables();
    assert!(pts.is_empty());
}

#[test]
fn test_get_pivot_tables_after_add() {
    let mut wb = make_pivot_workbook();
    let config = basic_pivot_config();
    wb.add_pivot_table(&config).unwrap();

    let pts = wb.get_pivot_tables();
    assert_eq!(pts.len(), 1);
    assert_eq!(pts[0].name, "PivotTable1");
    assert_eq!(pts[0].source_sheet, "Sheet1");
    assert_eq!(pts[0].source_range, "A1:C4");
    assert_eq!(pts[0].target_sheet, "Sheet1");
    assert_eq!(pts[0].location, "E1:F5");
}

#[test]
fn test_lazy_get_pivot_tables_without_mutation() {
    let mut wb = make_pivot_workbook();
    wb.add_pivot_table(&basic_pivot_config()).unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    let pts = wb2.get_pivot_tables();
    assert_eq!(pts.len(), 1);
    assert_eq!(pts[0].name, "PivotTable1");
    assert_eq!(pts[0].source_sheet, "Sheet1");
    assert_eq!(pts[0].source_range, "A1:C4");
    assert_eq!(pts[0].target_sheet, "Sheet1");
}

#[test]
fn test_delete_pivot_table() {
    let mut wb = make_pivot_workbook();
    let config = basic_pivot_config();
    wb.add_pivot_table(&config).unwrap();
    let table_rels_path = relationship_part_path(&wb.pivot_tables[0].0);
    let cache_rels_path = relationship_part_path(&wb.pivot_cache_defs[0].0);
    assert_eq!(wb.pivot_tables.len(), 1);

    wb.delete_pivot_table("PivotTable1").unwrap();
    assert!(wb.pivot_tables.is_empty());
    assert!(wb.pivot_cache_defs.is_empty());
    assert!(wb.pivot_cache_records.is_empty());
    assert!(wb.workbook_xml.pivot_caches.is_none());
    assert!(!wb.raw_graph_parts.contains_key(&table_rels_path));
    assert!(!wb.raw_graph_parts.contains_key(&cache_rels_path));
    // Content type overrides for pivot parts should be gone.
    let pivot_overrides: Vec<_> = wb
        .content_types
        .overrides
        .iter()
        .filter(|o| {
            o.content_type == mime_types::PIVOT_TABLE
                || o.content_type == mime_types::PIVOT_CACHE_DEFINITION
                || o.content_type == mime_types::PIVOT_CACHE_RECORDS
        })
        .collect();
    assert!(pivot_overrides.is_empty());
}

#[test]
fn test_delete_pivot_table_not_found() {
    let wb_result = Workbook::new().delete_pivot_table("NonExistent");
    assert!(wb_result.is_err());
    assert!(matches!(
        wb_result.unwrap_err(),
        Error::PivotTableNotFound { .. }
    ));
}

#[test]
fn test_pivot_table_save_open_roundtrip() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("pivot_roundtrip.xlsx");

    let mut wb = make_pivot_workbook();
    let config = basic_pivot_config();
    wb.add_pivot_table(&config).unwrap();

    wb.save(&path).unwrap();

    // Verify the ZIP contains pivot parts.
    let file = std::fs::File::open(&path).unwrap();
    let mut archive = zip::ZipArchive::new(file).unwrap();
    assert!(archive.by_name("xl/pivotTables/pivotTable1.xml").is_ok());
    assert!(archive
        .by_name("xl/pivotCache/pivotCacheDefinition1.xml")
        .is_ok());
    assert!(archive
        .by_name("xl/pivotCache/pivotCacheRecords1.xml")
        .is_ok());
    // Re-open and verify pivot table is parsed.
    let opts = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let wb2 = Workbook::open_with_options(&path, &opts).unwrap();
    assert_eq!(wb2.pivot_tables.len(), 1);
    assert_eq!(wb2.pivot_tables[0].1.name, "PivotTable1");
    assert_eq!(wb2.pivot_cache_defs.len(), 1);
    assert_eq!(wb2.pivot_cache_records.len(), 1);
}

#[test]
fn test_add_multiple_pivot_tables() {
    use crate::pivot::{AggregateFunction, PivotDataField, PivotField};
    let mut wb = make_pivot_workbook();

    let config1 = basic_pivot_config();
    wb.add_pivot_table(&config1).unwrap();

    let config2 = PivotTableConfig {
        name: "PivotTable2".to_string(),
        source_sheet: "Sheet1".to_string(),
        source_range: "A1:C4".to_string(),
        target_sheet: "Sheet1".to_string(),
        target_cell: "H1".to_string(),
        rows: vec![PivotField {
            name: "Region".to_string(),
        }],
        columns: vec![],
        data: vec![PivotDataField {
            name: "Sales".to_string(),
            function: AggregateFunction::Count,
            display_name: None,
        }],
    };
    wb.add_pivot_table(&config2).unwrap();

    assert_eq!(wb.pivot_tables.len(), 2);
    assert_eq!(wb.pivot_cache_defs.len(), 2);
    assert_eq!(wb.pivot_tables[0].1.cache_id, 0);
    assert_eq!(wb.pivot_tables[1].1.cache_id, 1);

    let pts = wb.get_pivot_tables();
    assert_eq!(pts.len(), 2);
    assert_eq!(pts[0].name, "PivotTable1");
    assert_eq!(pts[1].name, "PivotTable2");
}

#[test]
fn test_add_pivot_table_content_types_added() {
    let mut wb = make_pivot_workbook();
    let config = basic_pivot_config();
    wb.add_pivot_table(&config).unwrap();

    let has_pt_ct = wb.content_types.overrides.iter().any(|o| {
        o.content_type == mime_types::PIVOT_TABLE
            && o.part_name == "/xl/pivotTables/pivotTable1.xml"
    });
    assert!(has_pt_ct);

    let has_pcd_ct = wb.content_types.overrides.iter().any(|o| {
        o.content_type == mime_types::PIVOT_CACHE_DEFINITION
            && o.part_name == "/xl/pivotCache/pivotCacheDefinition1.xml"
    });
    assert!(has_pcd_ct);

    let has_pcr_ct = wb.content_types.overrides.iter().any(|o| {
        o.content_type == mime_types::PIVOT_CACHE_RECORDS
            && o.part_name == "/xl/pivotCache/pivotCacheRecords1.xml"
    });
    assert!(has_pcr_ct);
}

#[test]
fn test_add_pivot_table_avoids_existing_part_and_relationship_paths() {
    let mut wb = make_pivot_workbook();
    wb.unknown_parts.push((
        "xl/pivotTables/_rels/pivotTable1.xml.rels".to_string(),
        b"preserved".to_vec(),
    ));
    wb.unknown_parts.push((
        "xl/pivotCache/pivotCacheDefinition1.xml".to_string(),
        b"preserved".to_vec(),
    ));
    wb.unknown_parts.push((
        "xl/pivotCache/pivotCacheRecords1.xml".to_string(),
        b"preserved".to_vec(),
    ));

    wb.add_pivot_table(&basic_pivot_config()).unwrap();

    assert_eq!(wb.pivot_tables[0].0, "xl/pivotTables/pivotTable2.xml");
    assert_eq!(
        wb.pivot_cache_defs[0].0,
        "xl/pivotCache/pivotCacheDefinition2.xml"
    );
    assert_eq!(
        wb.pivot_cache_records[0].0,
        "xl/pivotCache/pivotCacheRecords2.xml"
    );
}

#[test]
fn test_add_pivot_table_workbook_rels_and_pivot_caches() {
    let mut wb = make_pivot_workbook();
    let config = basic_pivot_config();
    wb.add_pivot_table(&config).unwrap();

    // Workbook rels should have a pivot cache definition relationship.
    let cache_rel = wb
        .workbook_rels
        .relationships
        .iter()
        .find(|r| r.rel_type == rel_types::PIVOT_CACHE_DEF);
    assert!(cache_rel.is_some());
    let cache_rel = cache_rel.unwrap();
    assert_eq!(cache_rel.target, "pivotCache/pivotCacheDefinition1.xml");

    // Workbook XML should have pivot caches.
    let pivot_caches = wb.workbook_xml.pivot_caches.as_ref().unwrap();
    assert_eq!(pivot_caches.caches.len(), 1);
    assert_eq!(pivot_caches.caches[0].cache_id, 0);
    assert_eq!(pivot_caches.caches[0].r_id, cache_rel.id);
}

#[test]
fn test_add_pivot_table_worksheet_rels_added() {
    let mut wb = make_pivot_workbook();
    let config = basic_pivot_config();
    wb.add_pivot_table(&config).unwrap();

    // Sheet1 is index 0; its rels should have a pivot table relationship.
    let ws_rels = wb.worksheet_rels.get(&0).unwrap();
    let pt_rel = ws_rels
        .relationships
        .iter()
        .find(|r| r.rel_type == rel_types::PIVOT_TABLE);
    assert!(pt_rel.is_some());
    assert_eq!(pt_rel.unwrap().target, "../pivotTables/pivotTable1.xml");
}

#[test]
fn test_add_pivot_table_on_separate_target_sheet() {
    use crate::pivot::{AggregateFunction, PivotDataField, PivotField};
    let mut wb = make_pivot_workbook();
    wb.new_sheet("Report").unwrap();

    let config = PivotTableConfig {
        name: "CrossSheet".to_string(),
        source_sheet: "Sheet1".to_string(),
        source_range: "A1:C4".to_string(),
        target_sheet: "Report".to_string(),
        target_cell: "A1".to_string(),
        rows: vec![PivotField {
            name: "Name".to_string(),
        }],
        columns: vec![],
        data: vec![PivotDataField {
            name: "Sales".to_string(),
            function: AggregateFunction::Sum,
            display_name: None,
        }],
    };
    wb.add_pivot_table(&config).unwrap();

    let pts = wb.get_pivot_tables();
    assert_eq!(pts.len(), 1);
    assert_eq!(pts[0].target_sheet, "Report");
    assert_eq!(pts[0].source_sheet, "Sheet1");

    // Worksheet rels should be on the Report sheet (index 1).
    let ws_rels = wb.worksheet_rels.get(&1).unwrap();
    let pt_rel = ws_rels
        .relationships
        .iter()
        .find(|r| r.rel_type == rel_types::PIVOT_TABLE);
    assert!(pt_rel.is_some());
}

#[test]
fn test_pivot_table_invalid_source_range() {
    use crate::pivot::{AggregateFunction, PivotDataField, PivotField};
    let mut wb = make_pivot_workbook();
    let config = PivotTableConfig {
        name: "BadRange".to_string(),
        source_sheet: "Sheet1".to_string(),
        source_range: "INVALID".to_string(),
        target_sheet: "Sheet1".to_string(),
        target_cell: "E1".to_string(),
        rows: vec![PivotField {
            name: "Name".to_string(),
        }],
        columns: vec![],
        data: vec![PivotDataField {
            name: "Sales".to_string(),
            function: AggregateFunction::Sum,
            display_name: None,
        }],
    };
    let result = wb.add_pivot_table(&config);
    assert!(result.is_err());
}

#[test]
fn test_delete_pivot_table_then_add_another() {
    use crate::pivot::{AggregateFunction, PivotDataField, PivotField};
    let mut wb = make_pivot_workbook();
    let config1 = basic_pivot_config();
    wb.add_pivot_table(&config1).unwrap();
    wb.delete_pivot_table("PivotTable1").unwrap();

    let config2 = PivotTableConfig {
        name: "PivotTable2".to_string(),
        source_sheet: "Sheet1".to_string(),
        source_range: "A1:C4".to_string(),
        target_sheet: "Sheet1".to_string(),
        target_cell: "E1".to_string(),
        rows: vec![PivotField {
            name: "Region".to_string(),
        }],
        columns: vec![],
        data: vec![PivotDataField {
            name: "Sales".to_string(),
            function: AggregateFunction::Max,
            display_name: None,
        }],
    };
    wb.add_pivot_table(&config2).unwrap();

    assert_eq!(wb.pivot_tables.len(), 1);
    assert_eq!(wb.pivot_tables[0].1.name, "PivotTable2");
    assert_eq!(wb.pivot_cache_defs.len(), 1);
    assert_eq!(wb.pivot_cache_records.len(), 1);
    assert!(wb
        .raw_graph_parts
        .contains_key(&relationship_part_path(&wb.pivot_tables[0].0)));
    assert!(wb
        .raw_graph_parts
        .contains_key(&relationship_part_path(&wb.pivot_cache_defs[0].0)));
}

#[test]
fn test_pivot_table_cache_definition_stores_source_info() {
    let mut wb = make_pivot_workbook();
    let config = basic_pivot_config();
    wb.add_pivot_table(&config).unwrap();

    let pcd = &wb.pivot_cache_defs[0].1;
    let ws_source = pcd.cache_source.worksheet_source.as_ref().unwrap();
    assert_eq!(ws_source.sheet, "Sheet1");
    assert_eq!(ws_source.reference, "A1:C4");
    assert_eq!(pcd.cache_fields.fields.len(), 3);
    assert_eq!(pcd.cache_fields.fields[0].name, "Name");
    assert_eq!(pcd.cache_fields.fields[1].name, "Region");
    assert_eq!(pcd.cache_fields.fields[2].name, "Sales");
}

#[test]
fn test_pivot_table_populates_cache_records_and_shared_items() {
    let mut wb = make_pivot_workbook();
    wb.add_pivot_table(&basic_pivot_config()).unwrap();

    let pcd = &wb.pivot_cache_defs[0].1;
    assert_eq!(pcd.record_count, Some(3));
    assert_eq!(pcd.refresh_on_load, Some(true));
    assert_eq!(pcd.r_id.as_deref(), Some("rId1"));
    assert_eq!(
        pcd.cache_fields.fields[0]
            .shared_items
            .as_ref()
            .unwrap()
            .count,
        Some(3)
    );
    assert_eq!(
        pcd.cache_fields.fields[1]
            .shared_items
            .as_ref()
            .unwrap()
            .count,
        Some(2)
    );
    assert_eq!(
        pcd.cache_fields.fields[2]
            .shared_items
            .as_ref()
            .unwrap()
            .number_items
            .len(),
        3
    );

    let records = &wb.pivot_cache_records[0].1;
    assert_eq!(records.count, Some(3));
    assert_eq!(records.records.len(), 3);
    assert!(records
        .records
        .iter()
        .all(|record| { record.index_fields.len() == 3 && record.number_fields.is_empty() }));
}

#[test]
fn test_pivot_table_builds_complete_part_relationship_graph() {
    let mut wb = make_pivot_workbook();
    wb.add_pivot_table(&basic_pivot_config()).unwrap();

    let pt_path = &wb.pivot_tables[0].0;
    let cache_path = &wb.pivot_cache_defs[0].0;
    let pt_rels_path = relationship_part_path(pt_path);
    let cache_rels_path = relationship_part_path(cache_path);
    let pt_rels: Relationships =
        quick_xml::de::from_reader(wb.raw_graph_parts.get(&pt_rels_path).unwrap().as_slice())
            .unwrap();
    let cache_rels: Relationships =
        quick_xml::de::from_reader(wb.raw_graph_parts.get(&cache_rels_path).unwrap().as_slice())
            .unwrap();

    assert_eq!(pt_rels.relationships.len(), 1);
    assert_eq!(
        pt_rels.relationships[0].rel_type,
        rel_types::PIVOT_CACHE_DEF
    );
    assert_eq!(cache_rels.relationships.len(), 1);
    assert_eq!(
        cache_rels.relationships[0].rel_type,
        rel_types::PIVOT_CACHE_RECORDS
    );
    assert_eq!(
        wb.pivot_cache_defs[0].1.r_id.as_deref(),
        Some(cache_rels.relationships[0].id.as_str())
    );
}

#[test]
fn test_pivot_table_axis_items_and_output_location_range() {
    let mut wb = make_pivot_workbook();
    wb.add_pivot_table(&basic_pivot_config()).unwrap();

    let pt = &wb.pivot_tables[0].1;
    let row_items = pt.pivot_fields.fields[0].items.as_ref().unwrap();
    assert_eq!(row_items.items.len(), 4);
    assert_eq!(
        row_items.items.last().unwrap().item_type.as_deref(),
        Some("default")
    );
    assert_eq!(pt.location.reference, "E1:F5");
}

#[test]
fn test_get_pivot_tables_resolves_cache_through_workbook_relationship() {
    let mut wb = make_pivot_workbook();
    let first = basic_pivot_config();
    wb.add_pivot_table(&first).unwrap();

    let mut second = basic_pivot_config();
    second.name = "PivotTable2".to_string();
    second.source_range = "A1:B4".to_string();
    second.target_cell = "H1".to_string();
    second.data[0].name = "Region".to_string();
    wb.add_pivot_table(&second).unwrap();

    wb.pivot_cache_defs.swap(0, 1);
    let infos = wb.get_pivot_tables();
    assert_eq!(infos[0].source_range, "A1:C4");
    assert_eq!(infos[1].source_range, "A1:B4");
}

#[test]
fn test_pivot_table_field_names_from_data() {
    let mut wb = make_pivot_workbook();
    let config = basic_pivot_config();
    wb.add_pivot_table(&config).unwrap();

    let pt = &wb.pivot_tables[0].1;
    assert_eq!(pt.pivot_fields.fields.len(), 3);
    // Name is a row field.
    assert_eq!(pt.pivot_fields.fields[0].axis, Some("axisRow".to_string()));
    // Region is not used.
    assert_eq!(pt.pivot_fields.fields[1].axis, None);
    // Sales is a data field.
    assert_eq!(pt.pivot_fields.fields[2].data_field, Some(true));
}

#[test]
fn test_pivot_table_empty_header_row_error() {
    use crate::pivot::{AggregateFunction, PivotDataField, PivotField};
    let mut wb = Workbook::new();
    // No data set in the sheet.
    let config = PivotTableConfig {
        name: "Empty".to_string(),
        source_sheet: "Sheet1".to_string(),
        source_range: "A1:B1".to_string(),
        target_sheet: "Sheet1".to_string(),
        target_cell: "D1".to_string(),
        rows: vec![PivotField {
            name: "X".to_string(),
        }],
        columns: vec![],
        data: vec![PivotDataField {
            name: "Y".to_string(),
            function: AggregateFunction::Sum,
            display_name: None,
        }],
    };
    let result = wb.add_pivot_table(&config);
    assert!(result.is_err());
}

#[test]
fn pivot_source_limits_accept_exact_area_and_reject_plus_one_atomically() {
    let config = basic_pivot_config();
    let mut exact = make_pivot_workbook();
    let limits = TraversalLimits::new(4, 3, 12, 64 * 1024).unwrap();
    exact.add_pivot_table_with_limits(&config, limits).unwrap();
    assert_eq!(exact.pivot_tables.len(), 1);

    let mut over = make_pivot_workbook();
    let before_graph_parts = over.raw_graph_parts.len();
    let before_overrides = over.content_types.overrides.len();
    let before_workbook_rels = over.workbook_rels.relationships.len();
    let before_worksheet_rels = over.worksheet_rels.len();
    let before_pivot_caches = over
        .workbook_xml
        .pivot_caches
        .as_ref()
        .map_or(0, |caches| caches.caches.len());
    let limits = TraversalLimits::new(4, 3, 11, 64 * 1024).unwrap();
    let error = over
        .add_pivot_table_with_limits(&config, limits)
        .unwrap_err();
    let Error::ResourceLimitExceeded(metadata) = error else {
        panic!("expected resource limit error");
    };
    assert_eq!(
        metadata.dimension(),
        crate::resource::ResourceDimension::CellCount
    );
    assert_eq!(metadata.limit(), 11);
    assert_eq!(metadata.observed(), 12);
    assert!(over.pivot_tables.is_empty());
    assert!(over.pivot_cache_defs.is_empty());
    assert!(over.pivot_cache_records.is_empty());
    assert_eq!(over.raw_graph_parts.len(), before_graph_parts);
    assert_eq!(over.content_types.overrides.len(), before_overrides);
    assert_eq!(over.workbook_rels.relationships.len(), before_workbook_rels);
    assert_eq!(over.worksheet_rels.len(), before_worksheet_rels);
    assert_eq!(
        over.workbook_xml
            .pivot_caches
            .as_ref()
            .map_or(0, |caches| caches.caches.len()),
        before_pivot_caches
    );
}

#[test]
fn pivot_output_budget_accepts_exact_and_rejects_plus_one() {
    let config = basic_pivot_config();
    let accepts = |max_output_bytes| {
        let mut workbook = make_pivot_workbook();
        let limits = TraversalLimits::new(4, 3, 12, max_output_bytes).unwrap();
        workbook.add_pivot_table_with_limits(&config, limits)
    };

    let mut low = 1_u64;
    let mut high = 64 * 1024_u64;
    accepts(high).unwrap();
    while low < high {
        let midpoint = low + (high - low) / 2;
        if accepts(midpoint).is_ok() {
            high = midpoint;
        } else {
            low = midpoint + 1;
        }
    }
    let exact = low;
    accepts(exact).unwrap();

    let error = accepts(exact - 1).unwrap_err();
    let Error::ResourceLimitExceeded(metadata) = error else {
        panic!("expected output resource limit error");
    };
    assert_eq!(
        metadata.dimension(),
        crate::resource::ResourceDimension::OutputBytes
    );
    assert_eq!(metadata.limit(), exact - 1);
    assert_eq!(metadata.observed(), exact);
}

#[test]
fn pivot_config_strings_are_admitted_before_source_parsing() {
    let mut workbook = make_pivot_workbook();
    let before = workbook.save_to_buffer().unwrap();
    let mut config = basic_pivot_config();
    config.name = "x".repeat(32_000);
    config.source_range = "not-a-range".to_string();

    let limits = TraversalLimits::new(4, 3, 12, 1024).unwrap();
    let error = workbook
        .add_pivot_table_with_limits(&config, limits)
        .unwrap_err();
    let Error::ResourceLimitExceeded(metadata) = error else {
        panic!("expected config output limit error before source parsing");
    };
    assert_eq!(
        metadata.dimension(),
        crate::resource::ResourceDimension::OutputBytes
    );
    assert_eq!(metadata.limit(), 1024);
    assert_eq!(metadata.observed(), 1025);
    assert_eq!(workbook.save_to_buffer().unwrap(), before);
}

#[test]
fn pivot_config_collections_are_admitted_before_definition_allocation() {
    let mut workbook = make_pivot_workbook();
    let before = workbook.save_to_buffer().unwrap();
    let mut config = basic_pivot_config();
    config.source_range = "not-a-range".to_string();
    config.rows = (0..50_000)
        .map(|_| crate::pivot::PivotField {
            name: "Name".to_string(),
        })
        .collect();

    let limits = TraversalLimits::new(4, 3, 12, 64 * 1024).unwrap();
    let error = workbook
        .add_pivot_table_with_limits(&config, limits)
        .unwrap_err();
    let Error::ResourceLimitExceeded(metadata) = error else {
        panic!("expected definition output limit error before source parsing");
    };
    assert_eq!(
        metadata.dimension(),
        crate::resource::ResourceDimension::OutputBytes
    );
    assert_eq!(metadata.limit(), 64 * 1024);
    assert_eq!(metadata.observed(), 64 * 1024 + 1);
    assert_eq!(workbook.save_to_buffer().unwrap(), before);
}

#[test]
fn pivot_repeated_sst_amplification_is_bounded_and_atomic() {
    use crate::pivot::{AggregateFunction, PivotDataField, PivotField};

    let mut workbook = Workbook::new();
    workbook.set_cell_value("Sheet1", "A1", "Category").unwrap();
    let repeated = "x".repeat(32_000);
    for row in 2..=33 {
        workbook
            .set_cell_value("Sheet1", &format!("A{row}"), repeated.as_str())
            .unwrap();
    }
    assert_eq!(workbook.sst_runtime.len(), 2);

    let config = PivotTableConfig {
        name: "RepeatedSst".to_string(),
        source_sheet: "Sheet1".to_string(),
        source_range: "A1:A33".to_string(),
        target_sheet: "Sheet1".to_string(),
        target_cell: "C1".to_string(),
        rows: vec![PivotField {
            name: "Category".to_string(),
        }],
        columns: vec![],
        data: vec![PivotDataField {
            name: "Category".to_string(),
            function: AggregateFunction::Count,
            display_name: None,
        }],
    };
    let before = workbook.save_to_buffer().unwrap();
    let limits = TraversalLimits::new(33, 1, 33, 256 * 1024).unwrap();
    let error = workbook
        .add_pivot_table_with_limits(&config, limits)
        .unwrap_err();
    let Error::ResourceLimitExceeded(metadata) = error else {
        panic!("expected output resource limit error");
    };
    assert_eq!(
        metadata.dimension(),
        crate::resource::ResourceDimension::OutputBytes
    );
    assert_eq!(metadata.limit(), 256 * 1024);
    assert_eq!(metadata.observed(), 256 * 1024 + 1);
    assert!(workbook.pivot_tables.is_empty());
    assert!(workbook.pivot_cache_defs.is_empty());
    assert!(workbook.pivot_cache_records.is_empty());
    assert_eq!(workbook.save_to_buffer().unwrap(), before);
}

#[test]
fn pivot_source_preserves_far_rows_and_save_reopen_roundtrip() {
    use crate::pivot::{AggregateFunction, PivotDataField, PivotField};

    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1048575", "Category").unwrap();
    wb.set_cell_value("Sheet1", "A1048576", "North").unwrap();
    let config = PivotTableConfig {
        name: "FarRows".to_string(),
        source_sheet: "Sheet1".to_string(),
        source_range: "A1048575:A1048576".to_string(),
        target_sheet: "Sheet1".to_string(),
        target_cell: "C1".to_string(),
        rows: vec![PivotField {
            name: "Category".to_string(),
        }],
        columns: vec![],
        data: vec![PivotDataField {
            name: "Category".to_string(),
            function: AggregateFunction::Count,
            display_name: None,
        }],
    };
    let limits = TraversalLimits::new(2, 1, 2, 64 * 1024).unwrap();
    wb.add_pivot_table_with_limits(&config, limits).unwrap();
    assert_eq!(wb.pivot_cache_records[0].1.count, Some(1));

    let dir = TempDir::new().unwrap();
    let path = dir.path().join("far-row-pivot.xlsx");
    wb.save(&path).unwrap();
    let reopened = Workbook::open(&path).unwrap();
    let pivots = reopened.get_pivot_tables();
    assert_eq!(pivots.len(), 1);
    assert_eq!(pivots[0].source_range, "A1048575:A1048576");
}

#[test]
fn test_pivot_table_multiple_save_roundtrip() {
    use crate::pivot::{AggregateFunction, PivotDataField, PivotField};
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("multi_pivot.xlsx");

    let mut wb = make_pivot_workbook();
    let config1 = basic_pivot_config();
    wb.add_pivot_table(&config1).unwrap();

    let config2 = PivotTableConfig {
        name: "PT2".to_string(),
        source_sheet: "Sheet1".to_string(),
        source_range: "A1:C4".to_string(),
        target_sheet: "Sheet1".to_string(),
        target_cell: "H1".to_string(),
        rows: vec![PivotField {
            name: "Region".to_string(),
        }],
        columns: vec![],
        data: vec![PivotDataField {
            name: "Sales".to_string(),
            function: AggregateFunction::Min,
            display_name: None,
        }],
    };
    wb.add_pivot_table(&config2).unwrap();
    wb.save(&path).unwrap();

    let opts = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let wb2 = Workbook::open_with_options(&path, &opts).unwrap();
    assert_eq!(wb2.pivot_tables.len(), 2);
    let names: Vec<&str> = wb2
        .pivot_tables
        .iter()
        .map(|(_, pt)| pt.name.as_str())
        .collect();
    assert!(names.contains(&"PivotTable1"));
    assert!(names.contains(&"PT2"));
}

#[test]
fn test_add_slicer_drawing_id_overflow_is_atomic() {
    let mut wb = make_slicer_workbook();
    wb.add_shape(
        "Sheet1",
        &crate::shape::ShapeConfig {
            shape_type: crate::shape::ShapeType::Rect,
            from_cell: "J1".to_string(),
            to_cell: "K2".to_string(),
            text: None,
            fill_color: None,
            line_color: None,
            line_width: None,
        },
    )
    .unwrap();
    let (path, drawing) = &mut wb.drawings[0];
    let xml = std::str::from_utf8(drawing.as_bytes()).unwrap();
    let xml = xml.replacen("id=\"2\"", &format!("id=\"{}\"", u32::MAX), 1);
    *drawing = crate::workbook::drawing_doc::DrawingDoc::parse(path, xml.as_bytes()).unwrap();
    let before = wb.save_to_buffer().unwrap();

    let result = wb.add_slicer("Sheet1", &make_slicer_config("S1", "Status"));

    assert!(
        matches!(result, Err(Error::InvalidArgument(message)) if message == "drawing object ID overflow")
    );
    assert!(wb.slicer_defs.is_empty());
    assert!(wb.slicer_caches.is_empty());
    assert!(wb.workbook_xml.defined_names.is_none());
    assert_eq!(wb.save_to_buffer().unwrap(), before);
}

#[test]
fn test_calculate_all_with_dependency_order() {
    let mut wb = Workbook::new();
    // A1 = 10 (value)
    wb.set_cell_value("Sheet1", "A1", 10.0).unwrap();
    // A2 = A1 * 2 (formula depends on A1)
    wb.set_cell_value(
        "Sheet1",
        "A2",
        CellValue::Formula {
            expr: "A1*2".to_string(),
            result: None,
        },
    )
    .unwrap();
    // A3 = A2 + A1 (formula depends on A2 and A1)
    wb.set_cell_value(
        "Sheet1",
        "A3",
        CellValue::Formula {
            expr: "A2+A1".to_string(),
            result: None,
        },
    )
    .unwrap();

    wb.calculate_all().unwrap();

    // A2 should be 20 (10 * 2)
    let a2 = wb.get_cell_value("Sheet1", "A2").unwrap();
    match a2 {
        CellValue::Formula { result, .. } => {
            assert_eq!(*result.unwrap(), CellValue::Number(20.0));
        }
        _ => panic!("A2 should be a formula cell"),
    }

    // A3 should be 30 (20 + 10)
    let a3 = wb.get_cell_value("Sheet1", "A3").unwrap();
    match a3 {
        CellValue::Formula { result, .. } => {
            assert_eq!(*result.unwrap(), CellValue::Number(30.0));
        }
        _ => panic!("A3 should be a formula cell"),
    }
}

#[test]
fn test_calculate_all_isolates_formula_errors() {
    let mut wb = Workbook::new();
    for (cell, expr) in [
        ("A1", "1+1"),
        ("B1", "1+\"abc\""),
        ("C1", "NONEXISTENT(1)"),
        ("D1", "SUM(A:A)"),
        ("E1", "A1+3"),
        ("F1", "B1+1"),
        ("G1", "#N/A+1"),
    ] {
        wb.set_cell_value(
            "Sheet1",
            cell,
            CellValue::Formula {
                expr: expr.to_string(),
                result: None,
            },
        )
        .unwrap();
    }

    wb.calculate_all().unwrap();

    let cached = |cell: &str| match wb.get_cell_value("Sheet1", cell).unwrap() {
        CellValue::Formula {
            result: Some(result),
            ..
        } => *result,
        value => panic!("{cell} should have a cached formula result, got {value:?}"),
    };

    assert_eq!(cached("A1"), CellValue::Number(2.0));
    assert_eq!(cached("B1"), CellValue::Error("#VALUE!".to_string()));
    assert_eq!(cached("C1"), CellValue::Error("#NAME?".to_string()));
    // Whole-column references calculate; A1 is the only number in A.
    assert_eq!(cached("D1"), CellValue::Number(2.0));
    assert_eq!(cached("E1"), CellValue::Number(5.0));
    assert_eq!(cached("F1"), CellValue::Error("#VALUE!".to_string()));
    assert_eq!(cached("G1"), CellValue::Error("#N/A".to_string()));
}

#[test]
fn test_calculate_all_caches_range_errors_and_continues() {
    let mut wb = Workbook::new();
    for (cell, expr) in [
        ("A1", "1/0"),
        ("B1", "SUM(A1:A2)"),
        ("C1", "2+2"),
        ("C5", "ROW()"),
        ("D5", "COLUMN()"),
    ] {
        wb.set_cell_value(
            "Sheet1",
            cell,
            CellValue::Formula {
                expr: expr.to_string(),
                result: None,
            },
        )
        .unwrap();
    }

    wb.calculate_all().unwrap();

    let cached = |cell: &str| match wb.get_cell_value("Sheet1", cell).unwrap() {
        CellValue::Formula {
            result: Some(result),
            ..
        } => *result,
        value => panic!("{cell} should have a cached formula result, got {value:?}"),
    };

    assert_eq!(cached("A1"), CellValue::Error("#DIV/0!".to_string()));
    assert_eq!(cached("B1"), CellValue::Error("#DIV/0!".to_string()));
    assert_eq!(cached("C1"), CellValue::Number(4.0));
    assert_eq!(cached("C5"), CellValue::Number(5.0));
    assert_eq!(cached("D5"), CellValue::Number(4.0));
}

#[test]
fn test_calculate_all_no_formulas() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", 10.0).unwrap();
    wb.set_cell_value("Sheet1", "B1", 20.0).unwrap();
    // Should succeed without error when there are no formulas.
    wb.calculate_all().unwrap();
}

#[test]
fn test_calculate_all_no_formulas_keeps_lazy_sheet_clean() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", 10.0).unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let mut wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    assert!(!wb2.is_sheet_dirty(0));

    wb2.calculate_all().unwrap();
    assert!(
        !wb2.is_sheet_dirty(0),
        "calculate_all without formulas must not dirty the sheet"
    );
}

#[test]
fn test_calculate_all_cycle_detection() {
    let mut wb = Workbook::new();
    // A1 = B1, B1 = A1
    wb.set_cell_value(
        "Sheet1",
        "A1",
        CellValue::Formula {
            expr: "B1".to_string(),
            result: None,
        },
    )
    .unwrap();
    wb.set_cell_value(
        "Sheet1",
        "B1",
        CellValue::Formula {
            expr: "A1".to_string(),
            result: None,
        },
    )
    .unwrap();

    let result = wb.calculate_all();
    assert!(result.is_err());
    let err_str = result.unwrap_err().to_string();
    assert!(
        err_str.contains("circular reference"),
        "expected circular reference error, got: {err_str}"
    );
}

#[test]
fn test_calculate_all_resource_failure_is_atomic() {
    let mut wb = Workbook::new();
    wb.set_cell_value(
        "Sheet1",
        "A1",
        CellValue::Formula {
            expr: "1+1".to_string(),
            result: Some(Box::new(CellValue::Number(7.0))),
        },
    )
    .unwrap();
    wb.set_cell_value(
        "Sheet1",
        "B1",
        CellValue::Formula {
            expr: "A1+1".to_string(),
            result: Some(Box::new(CellValue::Number(8.0))),
        },
    )
    .unwrap();
    let buffer = wb.save_to_buffer().unwrap();
    let options = OpenOptions::new().read_mode(ReadMode::Lazy);
    let mut wb = Workbook::open_from_buffer_with_options(&buffer, &options).unwrap();
    let before_a1 = wb.get_cell_value("Sheet1", "A1").unwrap();
    let before_b1 = wb.get_cell_value("Sheet1", "B1").unwrap();
    assert!(!wb.is_sheet_dirty(0));
    let limits = crate::formula::budget::FormulaLimits {
        operation_input_bytes: 3,
        ..crate::formula::budget::FormulaLimits::secure_default()
    };

    let error = wb.calculate_all_with_limits(limits).unwrap_err();

    assert_eq!(
        error.resource_metadata().unwrap().dimension_code(),
        "input_bytes"
    );
    assert_eq!(wb.get_cell_value("Sheet1", "A1").unwrap(), before_a1);
    assert_eq!(wb.get_cell_value("Sheet1", "B1").unwrap(), before_b1);
    assert!(!wb.is_sheet_dirty(0));
}

/// Puts a cell whose shared-string index is out of bounds at `cell`.
fn inject_dangling_shared_string(wb: &mut Workbook, cell: &str) {
    wb.set_cell_value("Sheet1", cell, "placeholder").unwrap();
    let (col, row) = cell_name_to_coordinates(cell).unwrap();
    let ws = wb.worksheet_mut_by_index(0).unwrap();
    let row_pos = ws
        .sheet_data
        .rows
        .binary_search_by_key(&row, |r| r.r)
        .unwrap();
    let cells = &mut ws.sheet_data.rows[row_pos].cells;
    let cell_pos = cells.binary_search_by_key(&col, |c| c.col).unwrap();
    cells[cell_pos].t = CellTypeTag::SharedString;
    cells[cell_pos].v = Some("999".to_string());
}

/// Fills `A1` through column `count` of row 1 with one shared string.
fn fill_row_with_shared_string(wb: &mut Workbook, text: &str, count: u32) {
    for col in 1..=count {
        let cell = crate::utils::cell_ref::coordinates_to_cell_name(col, 1).unwrap();
        wb.set_cell_value("Sheet1", &cell, text).unwrap();
    }
}

fn read_limits(bytes: u64) -> crate::formula::budget::FormulaLimits {
    crate::formula::budget::FormulaLimits {
        operation_read_bytes: bytes,
        ..crate::formula::budget::FormulaLimits::secure_default()
    }
}

#[test]
fn test_evaluate_formula_reads_only_referenced_cells() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", 2.0).unwrap();
    inject_dangling_shared_string(&mut wb, "Z9");

    // The whole-workbook snapshot converted every cell, so the dangling
    // index failed even formulas that never read it.
    assert_eq!(
        wb.evaluate_formula("Sheet1", "A1*3").unwrap(),
        CellValue::Number(6.0)
    );
    let error = wb.evaluate_formula("Sheet1", "Z9").unwrap_err();
    assert!(
        matches!(&error, Error::Internal(message) if message == "SST index 999 out of bounds"),
        "unexpected error: {error:?}"
    );
}

#[test]
fn test_evaluate_formula_charges_materialized_cell_bytes() {
    let mut wb = Workbook::new();
    let text = "x".repeat(crate::utils::constants::MAX_CELL_CHARS);
    fill_row_with_shared_string(&mut wb, &text, 64);

    // 64 Excel-length cells materialize about 2 MiB, which the default
    // limit admits.
    assert_eq!(
        wb.evaluate_formula("Sheet1", "COUNTA(A1:BL1)").unwrap(),
        CellValue::Number(64.0)
    );
    let limits = read_limits(1024 * 1024);
    assert_eq!(
        wb.evaluate_formula_with_limits("Sheet1", "LEN(A1)", limits)
            .unwrap(),
        CellValue::Number(32_767.0)
    );
    let error = wb
        .evaluate_formula_with_limits("Sheet1", "COUNTA(A1:BL1)", limits)
        .unwrap_err();
    assert_eq!(
        error.resource_metadata().unwrap().dimension_code(),
        "output_bytes"
    );
}

#[test]
fn test_calculate_all_reads_only_referenced_cells() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", 2.0).unwrap();
    wb.set_cell_formula("Sheet1", "B1", "A1*3").unwrap();
    inject_dangling_shared_string(&mut wb, "Z9");

    wb.calculate_all().unwrap();
    match wb.get_cell_value("Sheet1", "B1").unwrap() {
        CellValue::Formula { result, .. } => {
            assert_eq!(result.as_deref(), Some(&CellValue::Number(6.0)));
        }
        value => panic!("B1 should be a formula cell, got {value:?}"),
    }

    wb.set_cell_formula("Sheet1", "C1", "Z9").unwrap();
    let error = wb.calculate_all().unwrap_err();
    assert!(
        matches!(&error, Error::Internal(message) if message == "SST index 999 out of bounds"),
        "unexpected error: {error:?}"
    );
}

#[test]
fn test_calculate_all_charges_materialized_cell_bytes_atomically() {
    let mut wb = Workbook::new();
    let text = "x".repeat(crate::utils::constants::MAX_CELL_CHARS);
    fill_row_with_shared_string(&mut wb, &text, 64);
    wb.set_cell_value(
        "Sheet1",
        "A2",
        CellValue::Formula {
            expr: "COUNTA(A1:BL1)".to_string(),
            result: Some(Box::new(CellValue::Number(7.0))),
        },
    )
    .unwrap();
    let buffer = wb.save_to_buffer().unwrap();
    let options = OpenOptions::new().read_mode(ReadMode::Lazy);
    let mut wb = Workbook::open_from_buffer_with_options(&buffer, &options).unwrap();
    let before = wb.get_cell_value("Sheet1", "A2").unwrap();

    let error = wb
        .calculate_all_with_limits(read_limits(1024 * 1024))
        .unwrap_err();

    assert_eq!(
        error.resource_metadata().unwrap().dimension_code(),
        "output_bytes"
    );
    assert_eq!(wb.get_cell_value("Sheet1", "A2").unwrap(), before);
    assert!(!wb.is_sheet_dirty(0));

    wb.calculate_all().unwrap();
    match wb.get_cell_value("Sheet1", "A2").unwrap() {
        CellValue::Formula { result, .. } => {
            assert_eq!(result.as_deref(), Some(&CellValue::Number(64.0)));
        }
        value => panic!("A2 should be a formula cell, got {value:?}"),
    }
}

/// Points every cell of `A1:A{rows}` at the shared string `text`
/// without hashing the text once per cell.
fn fill_column_with_shared_string(wb: &mut Workbook, text: &str, rows: u32) {
    wb.set_cell_value("Sheet1", "A1", text).unwrap();
    for row in 2..=rows {
        wb.set_cell_value("Sheet1", &format!("A{row}"), 0.0)
            .unwrap();
    }
    let ws = wb.worksheet_mut_by_index(0).unwrap();
    for row in &mut ws.sheet_data.rows {
        let cell = &mut row.cells[0];
        cell.t = CellTypeTag::SharedString;
        cell.v = Some("0".to_string());
    }
}

/// An empty workbook opened as untrusted, so it has the default limits.
fn untrusted_workbook() -> Workbook {
    let bytes = Workbook::new().save_to_buffer().unwrap();
    Workbook::open_from_buffer(&bytes).unwrap()
}

fn formula_limits(
    read_bytes: u64,
    per_formula_read_bytes: u64,
) -> crate::formula::budget::FormulaLimits {
    crate::formula::budget::FormulaLimits {
        operation_read_bytes: read_bytes,
        per_formula_read_bytes,
        ..crate::formula::budget::FormulaLimits::secure_default()
    }
}

#[test]
fn test_one_shared_string_cannot_amplify_formula_reads() {
    let mut wb = untrusted_workbook();
    let text = "x".repeat(crate::utils::constants::MAX_CELL_CHARS);
    fill_column_with_shared_string(&mut wb, &text, 131_072);
    let window = crate::formula::budget::FormulaLimits::secure_default().per_formula_read_bytes;

    let error = wb
        .evaluate_formula("Sheet1", "COUNTA(A1:A131072)")
        .unwrap_err();
    let metadata = error.resource_metadata().unwrap();
    assert_eq!(metadata.dimension_code(), "retained_bytes");
    assert_eq!(metadata.limit(), window);

    wb.set_cell_formula("Sheet1", "B1", "COUNTA(A1:A131072)")
        .unwrap();
    let error = wb.calculate_all().unwrap_err();
    let metadata = error.resource_metadata().unwrap();
    assert_eq!(metadata.dimension_code(), "retained_bytes");
    assert_eq!(metadata.limit(), window);
}

#[test]
fn test_large_range_is_rejected_before_it_is_materialized() {
    let mut wb = untrusted_workbook();
    wb.set_cell_value("Sheet1", "A1", 1.0).unwrap();
    // The blank cells of a large range cost no memory.
    assert_eq!(
        wb.evaluate_formula("Sheet1", "SUM(A1:Z1000000)").unwrap(),
        CellValue::Number(1.0)
    );
    let limits = crate::formula::budget::FormulaLimits {
        per_formula_read_bytes: 1024,
        ..crate::formula::budget::FormulaLimits::secure_default()
    };
    let error = wb
        .evaluate_formula_with_limits("Sheet1", "SUM(A1:J10)", limits)
        .unwrap_err();
    assert_eq!(
        error.resource_metadata().unwrap().dimension_code(),
        "retained_bytes"
    );
    let limits = crate::formula::budget::FormulaLimits {
        operation_range_cells: 64,
        ..crate::formula::budget::FormulaLimits::secure_default()
    };
    let error = wb
        .evaluate_formula_with_limits("Sheet1", "SUM(A1:XFD1048576)", limits)
        .unwrap_err();
    assert_eq!(
        error.resource_metadata().unwrap().dimension_code(),
        "range_cell_count"
    );
}

#[test]
fn test_formula_read_limits_are_exact() {
    let mut wb = untrusted_workbook();
    wb.set_cell_value("Sheet1", "A1", "abcd").unwrap();
    wb.set_cell_formula("Sheet1", "B1", "LEN(A1)").unwrap();
    wb.set_cell_formula("Sheet1", "B2", "LEN(A1)").unwrap();

    // Two formulas read four bytes each: the cumulative limit sees eight
    // and each formula's window sees four.
    wb.calculate_all_with_limits(formula_limits(8, 4)).unwrap();
    let error = wb
        .calculate_all_with_limits(formula_limits(7, 4))
        .unwrap_err();
    let metadata = error.resource_metadata().unwrap();
    assert_eq!(metadata.dimension_code(), "output_bytes");
    assert_eq!((metadata.limit(), metadata.observed()), (7, 8));

    let error = wb
        .calculate_all_with_limits(formula_limits(8, 3))
        .unwrap_err();
    let metadata = error.resource_metadata().unwrap();
    assert_eq!(metadata.dimension_code(), "retained_bytes");
    assert_eq!((metadata.limit(), metadata.observed()), (3, 4));

    let ceiling = crate::formula::budget::FormulaBudget::HARD_OPERATION_READ_BYTES;
    wb.calculate_all_with_limits(formula_limits(ceiling, 4))
        .unwrap();
    let error = wb
        .calculate_all_with_limits(formula_limits(ceiling + 1, 4))
        .unwrap_err();
    let metadata = error.resource_metadata().unwrap();
    assert_eq!(metadata.stage_code(), Some("validate"));
    assert_eq!(
        (metadata.limit(), metadata.observed()),
        (ceiling, ceiling + 1)
    );
}

#[test]
fn test_one_text_result_is_capped_by_per_formula_output_bytes() {
    let wb = untrusted_workbook();
    let cap = 16_384;
    let limits = crate::formula::budget::FormulaLimits {
        per_formula_output_bytes: cap,
        ..crate::formula::budget::FormulaLimits::secure_default()
    };
    // 64 replacements of 256 bytes make exactly the limit.
    let exact = wb
        .evaluate_formula_with_limits(
            "Sheet1",
            "SUBSTITUTE(REPT(\"a\",64),\"a\",REPT(\"b\",256))",
            limits,
        )
        .unwrap();
    assert_eq!(exact, CellValue::String("b".repeat(cap as usize)));
    let error = wb
        .evaluate_formula_with_limits(
            "Sheet1",
            "SUBSTITUTE(REPT(\"a\",64)&\"c\",\"a\",REPT(\"b\",256))",
            limits,
        )
        .unwrap_err();
    let metadata = error.resource_metadata().unwrap();
    assert_eq!(metadata.dimension_code(), "output_bytes");
    assert_eq!((metadata.limit(), metadata.observed()), (cap, cap + 1));
}

#[test]
fn test_calculate_all_write_back_is_linear_in_formula_rows() {
    // Formula cells sit below many value rows. Searching the rows for
    // every result took time proportional to formulas times rows.
    const VALUE_ROWS: u32 = 400_000;
    const FORMULA_ROWS: u32 = 40_000;
    let mut wb = Workbook::new();
    for row in 1..=VALUE_ROWS {
        wb.set_cell_value("Sheet1", &format!("A{row}"), 1.0)
            .unwrap();
    }
    for row in VALUE_ROWS + 1..=VALUE_ROWS + FORMULA_ROWS {
        wb.set_cell_formula("Sheet1", &format!("A{row}"), "1+1")
            .unwrap();
    }

    let started = std::time::Instant::now();
    wb.calculate_all().unwrap();
    let elapsed = started.elapsed();

    for row in [VALUE_ROWS + 1, VALUE_ROWS + FORMULA_ROWS] {
        match wb.get_cell_value("Sheet1", &format!("A{row}")).unwrap() {
            CellValue::Formula { result, .. } => {
                assert_eq!(result.as_deref(), Some(&CellValue::Number(2.0)));
            }
            value => panic!("A{row} should be a formula cell, got {value:?}"),
        }
    }
    assert!(
        elapsed < std::time::Duration::from_secs(20),
        "calculate_all took {elapsed:?} for {FORMULA_ROWS} formulas"
    );
}

#[test]
fn test_set_get_doc_props() {
    let mut wb = Workbook::new();
    let props = crate::doc_props::DocProperties {
        title: Some("My Title".to_string()),
        subject: Some("My Subject".to_string()),
        creator: Some("Author".to_string()),
        keywords: Some("rust, excel".to_string()),
        description: Some("A test workbook".to_string()),
        last_modified_by: Some("Editor".to_string()),
        revision: Some("2".to_string()),
        created: Some("2024-01-01T00:00:00Z".to_string()),
        modified: Some("2024-06-01T12:00:00Z".to_string()),
        category: Some("Testing".to_string()),
        content_status: Some("Draft".to_string()),
    };
    wb.set_doc_props(props);

    let got = wb.get_doc_props();
    assert_eq!(got.title.as_deref(), Some("My Title"));
    assert_eq!(got.subject.as_deref(), Some("My Subject"));
    assert_eq!(got.creator.as_deref(), Some("Author"));
    assert_eq!(got.keywords.as_deref(), Some("rust, excel"));
    assert_eq!(got.description.as_deref(), Some("A test workbook"));
    assert_eq!(got.last_modified_by.as_deref(), Some("Editor"));
    assert_eq!(got.revision.as_deref(), Some("2"));
    assert_eq!(got.created.as_deref(), Some("2024-01-01T00:00:00Z"));
    assert_eq!(got.modified.as_deref(), Some("2024-06-01T12:00:00Z"));
    assert_eq!(got.category.as_deref(), Some("Testing"));
    assert_eq!(got.content_status.as_deref(), Some("Draft"));
}

#[test]
fn test_set_get_app_props() {
    let mut wb = Workbook::new();
    let props = crate::doc_props::AppProperties {
        application: Some("SheetKit".to_string()),
        doc_security: Some(0),
        company: Some("Acme Corp".to_string()),
        app_version: Some("1.0.0".to_string()),
        manager: Some("Boss".to_string()),
        template: Some("default.xltx".to_string()),
    };
    wb.set_app_props(props);

    let got = wb.get_app_props();
    assert_eq!(got.application.as_deref(), Some("SheetKit"));
    assert_eq!(got.doc_security, Some(0));
    assert_eq!(got.company.as_deref(), Some("Acme Corp"));
    assert_eq!(got.app_version.as_deref(), Some("1.0.0"));
    assert_eq!(got.manager.as_deref(), Some("Boss"));
    assert_eq!(got.template.as_deref(), Some("default.xltx"));
}

#[test]
fn test_add_pivot_table_after_parsed_u32_max_cache_id() {
    let mut wb = make_pivot_workbook();
    wb.add_pivot_table(&basic_pivot_config()).unwrap();
    wb.pivot_tables[0].1.cache_id = u32::MAX;
    wb.workbook_xml.pivot_caches.as_mut().unwrap().caches[0].cache_id = u32::MAX;

    let mut config = basic_pivot_config();
    config.name = "PivotTable2".to_string();
    config.target_cell = "I1".to_string();
    wb.add_pivot_table(&config).unwrap();

    assert_eq!(wb.pivot_tables[1].1.cache_id, 0);
    let caches = &wb.workbook_xml.pivot_caches.as_ref().unwrap().caches;
    let ids: Vec<u32> = caches.iter().map(|cache| cache.cache_id).collect();
    assert_eq!(ids, vec![u32::MAX, 0]);
}

#[test]
fn test_add_pivot_table_reuses_lowest_free_cache_id() {
    let mut wb = make_pivot_workbook();
    wb.add_pivot_table(&basic_pivot_config()).unwrap();
    wb.pivot_tables[0].1.cache_id = 5;
    wb.workbook_xml.pivot_caches.as_mut().unwrap().caches[0].cache_id = 5;

    let mut config = basic_pivot_config();
    config.name = "PivotTable2".to_string();
    config.target_cell = "I1".to_string();
    wb.add_pivot_table(&config).unwrap();

    assert_eq!(wb.pivot_tables[1].1.cache_id, 0);
}

#[test]
fn test_custom_property_package_rel_id_does_not_collide() {
    let mut wb = Workbook::new();
    let count = wb.package_rels.relationships.len();
    wb.package_rels.relationships[0].id = format!("rId{}", count + 1);

    wb.set_custom_property("Key", crate::doc_props::CustomPropertyValue::Int(1));

    let ids: std::collections::HashSet<&str> = wb
        .package_rels
        .relationships
        .iter()
        .map(|rel| rel.id.as_str())
        .collect();
    assert_eq!(ids.len(), wb.package_rels.relationships.len());
    assert!(wb
        .package_rels
        .relationships
        .iter()
        .any(|rel| rel.rel_type == rel_types::CUSTOM_PROPERTIES));
}

#[test]
fn test_custom_property_crud() {
    let mut wb = Workbook::new();

    // Set
    wb.set_custom_property(
        "Project",
        crate::doc_props::CustomPropertyValue::String("SheetKit".to_string()),
    );

    // Get
    let val = wb.get_custom_property("Project");
    assert_eq!(
        val,
        Some(crate::doc_props::CustomPropertyValue::String(
            "SheetKit".to_string()
        ))
    );

    // Update
    wb.set_custom_property(
        "Project",
        crate::doc_props::CustomPropertyValue::String("Updated".to_string()),
    );
    let val = wb.get_custom_property("Project");
    assert_eq!(
        val,
        Some(crate::doc_props::CustomPropertyValue::String(
            "Updated".to_string()
        ))
    );

    // Delete
    assert!(wb.delete_custom_property("Project"));
    assert!(wb.get_custom_property("Project").is_none());
    assert!(!wb.delete_custom_property("Project")); // already gone
}

#[test]
fn test_doc_props_save_open_roundtrip() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("doc_props.xlsx");

    let mut wb = Workbook::new();
    wb.set_doc_props(crate::doc_props::DocProperties {
        title: Some("Test Title".to_string()),
        creator: Some("Test Author".to_string()),
        created: Some("2024-01-01T00:00:00Z".to_string()),
        ..Default::default()
    });
    wb.set_app_props(crate::doc_props::AppProperties {
        application: Some("SheetKit".to_string()),
        company: Some("TestCorp".to_string()),
        ..Default::default()
    });
    wb.set_custom_property("Version", crate::doc_props::CustomPropertyValue::Int(42));
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let doc = wb2.get_doc_props();
    assert_eq!(doc.title.as_deref(), Some("Test Title"));
    assert_eq!(doc.creator.as_deref(), Some("Test Author"));
    assert_eq!(doc.created.as_deref(), Some("2024-01-01T00:00:00Z"));

    let app = wb2.get_app_props();
    assert_eq!(app.application.as_deref(), Some("SheetKit"));
    assert_eq!(app.company.as_deref(), Some("TestCorp"));

    let custom = wb2.get_custom_property("Version");
    assert_eq!(custom, Some(crate::doc_props::CustomPropertyValue::Int(42)));
}

#[test]
fn test_open_without_doc_props() {
    // A newly created workbook saved without setting doc props should
    // still open gracefully (core/app/custom properties are all None).
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("no_props.xlsx");

    let wb = Workbook::new();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let doc = wb2.get_doc_props();
    assert!(doc.title.is_none());
    assert!(doc.creator.is_none());

    let app = wb2.get_app_props();
    assert!(app.application.is_none());

    assert!(wb2.get_custom_property("anything").is_none());
}

#[test]
fn test_custom_property_multiple_types() {
    let mut wb = Workbook::new();

    wb.set_custom_property(
        "StringProp",
        crate::doc_props::CustomPropertyValue::String("hello".to_string()),
    );
    wb.set_custom_property("IntProp", crate::doc_props::CustomPropertyValue::Int(-7));
    wb.set_custom_property(
        "FloatProp",
        crate::doc_props::CustomPropertyValue::Float(3.15),
    );
    wb.set_custom_property(
        "BoolProp",
        crate::doc_props::CustomPropertyValue::Bool(true),
    );
    wb.set_custom_property(
        "DateProp",
        crate::doc_props::CustomPropertyValue::DateTime("2024-01-01T00:00:00Z".to_string()),
    );

    assert_eq!(
        wb.get_custom_property("StringProp"),
        Some(crate::doc_props::CustomPropertyValue::String(
            "hello".to_string()
        ))
    );
    assert_eq!(
        wb.get_custom_property("IntProp"),
        Some(crate::doc_props::CustomPropertyValue::Int(-7))
    );
    assert_eq!(
        wb.get_custom_property("FloatProp"),
        Some(crate::doc_props::CustomPropertyValue::Float(3.15))
    );
    assert_eq!(
        wb.get_custom_property("BoolProp"),
        Some(crate::doc_props::CustomPropertyValue::Bool(true))
    );
    assert_eq!(
        wb.get_custom_property("DateProp"),
        Some(crate::doc_props::CustomPropertyValue::DateTime(
            "2024-01-01T00:00:00Z".to_string()
        ))
    );
}

#[test]
fn test_doc_props_default_values() {
    let wb = Workbook::new();
    let doc = wb.get_doc_props();
    assert!(doc.title.is_none());
    assert!(doc.subject.is_none());
    assert!(doc.creator.is_none());
    assert!(doc.keywords.is_none());
    assert!(doc.description.is_none());
    assert!(doc.last_modified_by.is_none());
    assert!(doc.revision.is_none());
    assert!(doc.created.is_none());
    assert!(doc.modified.is_none());
    assert!(doc.category.is_none());
    assert!(doc.content_status.is_none());

    let app = wb.get_app_props();
    assert!(app.application.is_none());
    assert!(app.doc_security.is_none());
    assert!(app.company.is_none());
    assert!(app.app_version.is_none());
    assert!(app.manager.is_none());
    assert!(app.template.is_none());
}

#[test]
fn test_lazy_get_doc_properties_without_mutation() {
    let mut wb = Workbook::new();
    wb.set_doc_props(crate::doc_props::DocProperties {
        title: Some("Deferred Title".to_string()),
        creator: Some("Deferred Author".to_string()),
        ..Default::default()
    });
    wb.set_app_props(crate::doc_props::AppProperties {
        company: Some("Deferred Corp".to_string()),
        application: Some("SheetKit".to_string()),
        ..Default::default()
    });
    wb.set_custom_property(
        "DeferredVersion",
        crate::doc_props::CustomPropertyValue::Int(7),
    );
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();

    let doc = wb2.get_doc_props();
    assert_eq!(doc.title.as_deref(), Some("Deferred Title"));
    assert_eq!(doc.creator.as_deref(), Some("Deferred Author"));

    let app = wb2.get_app_props();
    assert_eq!(app.company.as_deref(), Some("Deferred Corp"));
    assert_eq!(app.application.as_deref(), Some("SheetKit"));

    assert_eq!(
        wb2.get_custom_property("DeferredVersion"),
        Some(crate::doc_props::CustomPropertyValue::Int(7))
    );
}

#[test]
fn test_add_sparkline_and_get_sparklines() {
    let mut wb = Workbook::new();
    let config = crate::sparkline::SparklineConfig::new("Sheet1!A1:A10", "B1");
    wb.add_sparkline("Sheet1", &config).unwrap();

    let sparklines = wb.get_sparklines("Sheet1").unwrap();
    assert_eq!(sparklines.len(), 1);
    assert_eq!(sparklines[0].data_range, "Sheet1!A1:A10");
    assert_eq!(sparklines[0].location, "B1");
}

#[test]
fn test_add_multiple_sparklines_to_same_sheet() {
    let mut wb = Workbook::new();
    let config1 = crate::sparkline::SparklineConfig::new("Sheet1!A1:A10", "B1");
    let config2 = crate::sparkline::SparklineConfig::new("Sheet1!A1:A10", "B2");
    let mut config3 = crate::sparkline::SparklineConfig::new("Sheet1!C1:C10", "D1");
    config3.sparkline_type = crate::sparkline::SparklineType::Column;

    wb.add_sparkline("Sheet1", &config1).unwrap();
    wb.add_sparkline("Sheet1", &config2).unwrap();
    wb.add_sparkline("Sheet1", &config3).unwrap();

    let sparklines = wb.get_sparklines("Sheet1").unwrap();
    assert_eq!(sparklines.len(), 3);
    assert_eq!(
        sparklines[2].sparkline_type,
        crate::sparkline::SparklineType::Column
    );
}

#[test]
fn test_remove_sparkline_by_location() {
    let mut wb = Workbook::new();
    let config1 = crate::sparkline::SparklineConfig::new("Sheet1!A1:A10", "B1");
    let config2 = crate::sparkline::SparklineConfig::new("Sheet1!A1:A10", "B2");
    wb.add_sparkline("Sheet1", &config1).unwrap();
    wb.add_sparkline("Sheet1", &config2).unwrap();

    wb.remove_sparkline("Sheet1", "B1").unwrap();

    let sparklines = wb.get_sparklines("Sheet1").unwrap();
    assert_eq!(sparklines.len(), 1);
    assert_eq!(sparklines[0].location, "B2");
}

#[test]
fn test_remove_nonexistent_sparkline_returns_error() {
    let mut wb = Workbook::new();
    let result = wb.remove_sparkline("Sheet1", "Z99");
    assert!(result.is_err());
}

#[test]
fn test_sparkline_on_nonexistent_sheet_returns_error() {
    let mut wb = Workbook::new();
    let config = crate::sparkline::SparklineConfig::new("Sheet1!A1:A10", "B1");
    let result = wb.add_sparkline("NoSuchSheet", &config);
    assert!(result.is_err());
    assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));

    let result = wb.get_sparklines("NoSuchSheet");
    assert!(result.is_err());
}

#[test]
fn test_sparkline_save_open_roundtrip() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("sparkline_roundtrip.xlsx");

    let mut wb = Workbook::new();
    for i in 1..=10 {
        wb.set_cell_value(
            "Sheet1",
            &format!("A{i}"),
            CellValue::Number(i as f64 * 10.0),
        )
        .unwrap();
    }

    let mut config = crate::sparkline::SparklineConfig::new("Sheet1!A1:A10", "B1");
    config.sparkline_type = crate::sparkline::SparklineType::Column;
    config.markers = true;
    config.high_point = true;
    config.line_weight = Some(1.5);

    wb.add_sparkline("Sheet1", &config).unwrap();

    let config2 = crate::sparkline::SparklineConfig::new("Sheet1!A1:A5", "C1");
    wb.add_sparkline("Sheet1", &config2).unwrap();

    wb.save(&path).unwrap();

    let opts = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let wb2 = Workbook::open_with_options(&path, &opts).unwrap();
    let sparklines = wb2.get_sparklines("Sheet1").unwrap();
    assert_eq!(sparklines.len(), 2);
    assert_eq!(sparklines[0].data_range, "Sheet1!A1:A10");
    assert_eq!(sparklines[0].location, "B1");
    assert_eq!(
        sparklines[0].sparkline_type,
        crate::sparkline::SparklineType::Column
    );
    assert!(sparklines[0].markers);
    assert!(sparklines[0].high_point);
    assert_eq!(sparklines[0].line_weight, Some(1.5));
    assert_eq!(sparklines[1].data_range, "Sheet1!A1:A5");
    assert_eq!(sparklines[1].location, "C1");
}

#[test]
fn lazy_sparklines_match_eager_and_preserve_existing_configs_on_mutation() {
    let mut source = Workbook::new();
    let mut existing = crate::sparkline::SparklineConfig::new("Sheet1!A1:A3", "B1");
    existing.sparkline_type = crate::sparkline::SparklineType::Column;
    existing.markers = true;
    existing.line_weight = Some(1.5);
    source.add_sparkline("Sheet1", &existing).unwrap();
    let bytes = source.save_to_buffer().unwrap();

    let eager_options = OpenOptions::new()
        .read_mode(ReadMode::Eager)
        .aux_parts(AuxParts::EagerLoad);
    let eager = Workbook::open_from_buffer_with_options(&bytes, &eager_options).unwrap();
    let mut lazy = Workbook::open_from_buffer(&bytes).unwrap();
    let lazy_configs = lazy.get_sparklines("Sheet1").unwrap();
    let eager_configs = eager.get_sparklines("Sheet1").unwrap();
    assert_eq!(lazy_configs.len(), 1);
    assert_eq!(lazy_configs[0].data_range, eager_configs[0].data_range);
    assert_eq!(lazy_configs[0].location, eager_configs[0].location);
    assert_eq!(
        lazy_configs[0].sparkline_type,
        eager_configs[0].sparkline_type
    );
    assert_eq!(lazy_configs[0].markers, eager_configs[0].markers);
    assert_eq!(lazy_configs[0].line_weight, eager_configs[0].line_weight);

    let added = crate::sparkline::SparklineConfig::new("Sheet1!C1:C3", "D1");
    lazy.add_sparkline("Sheet1", &added).unwrap();
    let reopened = Workbook::open_from_buffer(&lazy.save_to_buffer().unwrap()).unwrap();
    let configs = reopened.get_sparklines("Sheet1").unwrap();
    assert_eq!(configs.len(), 2);
    assert_eq!(configs[0].data_range, existing.data_range);
    assert_eq!(configs[0].location, existing.location);
    assert_eq!(configs[0].sparkline_type, existing.sparkline_type);
    assert_eq!(configs[0].markers, existing.markers);
    assert_eq!(configs[0].line_weight, existing.line_weight);
    assert_eq!(configs[1].data_range, added.data_range);
    assert_eq!(configs[1].location, added.location);

    let mut lazy = Workbook::open_from_buffer(&bytes).unwrap();
    lazy.remove_sparkline("Sheet1", "B1").unwrap();
    assert!(lazy.get_sparklines("Sheet1").unwrap().is_empty());
    let reopened = Workbook::open_from_buffer(&lazy.save_to_buffer().unwrap()).unwrap();
    assert!(reopened.get_sparklines("Sheet1").unwrap().is_empty());
}

#[test]
fn test_sparkline_empty_sheet_returns_empty_vec() {
    let wb = Workbook::new();
    let sparklines = wb.get_sparklines("Sheet1").unwrap();
    assert!(sparklines.is_empty());
}

fn make_table_config(cols: &[&str]) -> crate::table::TableConfig {
    let end = crate::utils::cell_ref::coordinates_to_cell_name(cols.len() as u32, 10)
        .expect("test table columns must fit within worksheet bounds");
    crate::table::TableConfig {
        name: "Table1".to_string(),
        display_name: "Table1".to_string(),
        range: format!("A1:{end}"),
        columns: cols
            .iter()
            .map(|c| crate::table::TableColumn {
                name: c.to_string(),
                totals_row_function: None,
                totals_row_label: None,
            })
            .collect(),
        ..crate::table::TableConfig::default()
    }
}

fn make_slicer_workbook() -> Workbook {
    let mut wb = Workbook::new();
    let table = make_table_config(&["Status", "Region", "Category", "Col1", "Col2"]);
    wb.add_table("Sheet1", &table).unwrap();
    wb
}

fn make_slicer_config(name: &str, col: &str) -> crate::slicer::SlicerConfig {
    crate::slicer::SlicerConfig {
        name: name.to_string(),
        cell: "F1".to_string(),
        table_name: "Table1".to_string(),
        column_name: col.to_string(),
        caption: None,
        style: None,
        width: None,
        height: None,
        show_caption: None,
        column_count: None,
    }
}

#[test]
fn test_add_slicer_basic() {
    let mut wb = make_slicer_workbook();
    let config = make_slicer_config("StatusFilter", "Status");
    wb.add_slicer("Sheet1", &config).unwrap();

    let slicers = wb.get_slicers("Sheet1").unwrap();
    assert_eq!(slicers.len(), 1);
    assert_eq!(slicers[0].name, "StatusFilter");
    assert_eq!(slicers[0].column_name, "Status");
    assert_eq!(slicers[0].table_name, "Table1");
}

#[test]
fn test_add_slicer_with_options() {
    let mut wb = make_slicer_workbook();
    let config = crate::slicer::SlicerConfig {
        name: "RegionSlicer".to_string(),
        cell: "G2".to_string(),
        table_name: "Table1".to_string(),
        column_name: "Region".to_string(),
        caption: Some("Filter by Region".to_string()),
        style: Some("SlicerStyleLight1".to_string()),
        width: Some(300),
        height: Some(250),
        show_caption: Some(true),
        column_count: Some(2),
    };
    wb.add_slicer("Sheet1", &config).unwrap();

    let slicers = wb.get_slicers("Sheet1").unwrap();
    assert_eq!(slicers.len(), 1);
    assert_eq!(slicers[0].caption, "Filter by Region");
    assert_eq!(slicers[0].style, Some("SlicerStyleLight1".to_string()));
}

#[test]
fn test_add_slicer_duplicate_name() {
    let mut wb = make_slicer_workbook();
    let config = make_slicer_config("MySlicer", "Status");
    wb.add_slicer("Sheet1", &config).unwrap();

    let result = wb.add_slicer("Sheet1", &config);
    assert!(result.is_err());
    assert!(result.unwrap_err().to_string().contains("already exists"));
}

#[test]
fn test_add_slicer_invalid_sheet() {
    let mut wb = make_slicer_workbook();
    let config = make_slicer_config("S1", "Status");
    let result = wb.add_slicer("NoSuchSheet", &config);
    assert!(result.is_err());
}

#[test]
fn test_add_slicer_table_not_found() {
    let mut wb = Workbook::new();
    let config = crate::slicer::SlicerConfig {
        name: "S1".to_string(),
        cell: "F1".to_string(),
        table_name: "NonExistent".to_string(),
        column_name: "Col".to_string(),
        caption: None,
        style: None,
        width: None,
        height: None,
        show_caption: None,
        column_count: None,
    };
    let result = wb.add_slicer("Sheet1", &config);
    assert!(result.is_err());
    assert!(matches!(result.unwrap_err(), Error::TableNotFound { .. }));
}

#[test]
fn test_add_slicer_column_not_found() {
    let mut wb = make_slicer_workbook();
    let config = crate::slicer::SlicerConfig {
        name: "S1".to_string(),
        cell: "F1".to_string(),
        table_name: "Table1".to_string(),
        column_name: "NonExistentColumn".to_string(),
        caption: None,
        style: None,
        width: None,
        height: None,
        show_caption: None,
        column_count: None,
    };
    let result = wb.add_slicer("Sheet1", &config);
    assert!(result.is_err());
    assert!(matches!(
        result.unwrap_err(),
        Error::TableColumnNotFound { .. }
    ));
}

#[test]
fn test_add_slicer_correct_table_id_and_column() {
    let mut wb = make_slicer_workbook();
    let config = make_slicer_config("RegFilter", "Region");
    wb.add_slicer("Sheet1", &config).unwrap();

    // Region is at index 1 (0-based), so column should be 2 (1-based).
    let cache = &wb.slicer_caches[0].1;
    let tsc = cache.table_slicer_cache.as_ref().unwrap();
    assert_eq!(tsc.table_id, 1);
    assert_eq!(tsc.column, 2);
}

#[test]
fn test_get_slicers_resolves_table_name() {
    let mut wb = make_slicer_workbook();
    wb.add_slicer("Sheet1", &make_slicer_config("S1", "Category"))
        .unwrap();

    let slicers = wb.get_slicers("Sheet1").unwrap();
    assert_eq!(slicers.len(), 1);
    assert_eq!(slicers[0].table_name, "Table1");
    assert_eq!(slicers[0].column_name, "Category");
}

#[test]
fn test_get_slicers_resolves_nonsequential_table_column_id() {
    let mut wb = make_slicer_workbook();
    wb.tables[0].1.table_columns.columns[2].id = 17;
    wb.add_slicer("Sheet1", &make_slicer_config("S1", "Category"))
        .unwrap();

    let slicers = wb.get_slicers("Sheet1").unwrap();
    assert_eq!(slicers[0].column_name, "Category");
    assert_eq!(
        wb.slicer_caches[0]
            .1
            .table_slicer_cache
            .as_ref()
            .unwrap()
            .column,
        17
    );
}

#[test]
fn test_get_slicers_empty() {
    let wb = Workbook::new();
    let slicers = wb.get_slicers("Sheet1").unwrap();
    assert!(slicers.is_empty());
}

#[test]
fn test_delete_slicer() {
    let mut wb = make_slicer_workbook();
    let config = make_slicer_config("S1", "Status");
    wb.add_slicer("Sheet1", &config).unwrap();

    assert_eq!(wb.get_slicers("Sheet1").unwrap().len(), 1);

    wb.delete_slicer("Sheet1", "S1").unwrap();
    assert_eq!(wb.get_slicers("Sheet1").unwrap().len(), 0);
}

#[test]
fn test_delete_slicer_not_found() {
    let mut wb = Workbook::new();
    let result = wb.delete_slicer("Sheet1", "NonExistent");
    assert!(result.is_err());
    assert!(result.unwrap_err().to_string().contains("not found"));
}

#[test]
fn test_delete_slicer_rejects_name_from_another_sheet_without_mutation() {
    let mut wb = make_slicer_workbook();
    wb.new_sheet("Other").unwrap();
    wb.add_slicer("Sheet1", &make_slicer_config("S1", "Status"))
        .unwrap();
    let before = wb.save_to_buffer().unwrap();

    let result = wb.delete_slicer("Other", "S1");

    assert!(matches!(result, Err(Error::SlicerNotFound { .. })));
    assert_eq!(wb.get_slicers("Sheet1").unwrap().len(), 1);
    assert_eq!(wb.save_to_buffer().unwrap(), before);
}

#[test]
fn test_delete_slicer_cleans_content_types() {
    let mut wb = make_slicer_workbook();
    let config = make_slicer_config("S1", "Status");
    wb.add_slicer("Sheet1", &config).unwrap();

    let ct_before = wb.content_types.overrides.len();
    wb.delete_slicer("Sheet1", "S1").unwrap();
    let ct_after = wb.content_types.overrides.len();

    // The slicer, cache, and now-empty drawing overrides are removed.
    assert_eq!(ct_before - ct_after, 3);
}

#[test]
fn test_delete_slicer_cleans_workbook_rels() {
    let mut wb = make_slicer_workbook();
    let config = make_slicer_config("S1", "Status");
    wb.add_slicer("Sheet1", &config).unwrap();

    let has_cache_rel = wb
        .workbook_rels
        .relationships
        .iter()
        .any(|r| r.rel_type == rel_types::SLICER_CACHE);
    assert!(has_cache_rel);

    wb.delete_slicer("Sheet1", "S1").unwrap();

    let has_cache_rel = wb
        .workbook_rels
        .relationships
        .iter()
        .any(|r| r.rel_type == rel_types::SLICER_CACHE);
    assert!(!has_cache_rel);
}

#[test]
fn test_delete_slicer_preserves_a_cache_used_by_another_view() {
    let mut wb = make_slicer_workbook();
    wb.add_slicer("Sheet1", &make_slicer_config("S1", "Status"))
        .unwrap();
    wb.add_slicer("Sheet1", &make_slicer_config("S2", "Region"))
        .unwrap();
    let shared_cache = wb.slicer_defs[0].1.slicers[0].cache.clone();
    wb.slicer_defs[1].1.slicers[0].cache = shared_cache.clone();

    wb.delete_slicer("Sheet1", "S1").unwrap();

    assert!(wb
        .slicer_caches
        .iter()
        .any(|(_, cache)| cache.name == shared_cache));
    assert!(wb
        .workbook_rels
        .relationships
        .iter()
        .any(|relationship| relationship.rel_type == rel_types::SLICER_CACHE));
    assert!(wb.workbook_xml.defined_names.as_ref().is_some_and(|names| {
        names
            .defined_names
            .iter()
            .any(|defined| defined.name == shared_cache)
    }));
}

#[test]
fn test_multiple_slicers_on_same_sheet() {
    let mut wb = make_slicer_workbook();
    wb.add_slicer("Sheet1", &make_slicer_config("S1", "Col1"))
        .unwrap();
    wb.add_slicer("Sheet1", &make_slicer_config("S2", "Col2"))
        .unwrap();

    let slicers = wb.get_slicers("Sheet1").unwrap();
    assert_eq!(slicers.len(), 2);
}

#[test]
fn test_slicer_roundtrip() {
    let tmp = TempDir::new().unwrap();
    let path = tmp.path().join("slicer_rt.xlsx");

    let mut wb = make_slicer_workbook();
    wb.add_slicer("Sheet1", &make_slicer_config("MySlicer", "Category"))
        .unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let slicers = wb2.get_slicers("Sheet1").unwrap();
    assert_eq!(slicers.len(), 1);
    assert_eq!(slicers[0].name, "MySlicer");
    assert_eq!(slicers[0].column_name, "Category");
    assert_eq!(slicers[0].table_name, "Table1");
}

#[test]
fn test_lazy_get_slicers_without_mutation() {
    let mut wb = make_slicer_workbook();
    wb.add_slicer("Sheet1", &make_slicer_config("LazySlicer", "Status"))
        .unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    let slicers = wb2.get_slicers("Sheet1").unwrap();
    assert_eq!(slicers.len(), 1);
    assert_eq!(slicers[0].name, "LazySlicer");
    assert_eq!(slicers[0].column_name, "Status");
    assert_eq!(slicers[0].table_name, "Table1");
}

#[test]
fn test_slicer_content_types_added() {
    let mut wb = make_slicer_workbook();
    wb.add_slicer("Sheet1", &make_slicer_config("S1", "Status"))
        .unwrap();

    let has_slicer_ct = wb
        .content_types
        .overrides
        .iter()
        .any(|o| o.content_type == mime_types::SLICER);
    let has_cache_ct = wb
        .content_types
        .overrides
        .iter()
        .any(|o| o.content_type == mime_types::SLICER_CACHE);

    assert!(has_slicer_ct);
    assert!(has_cache_ct);
}

#[test]
fn test_slicer_worksheet_rels_added() {
    let mut wb = make_slicer_workbook();
    wb.add_slicer("Sheet1", &make_slicer_config("S1", "Status"))
        .unwrap();

    let rels = wb.worksheet_rels.get(&0).unwrap();
    let has_slicer_rel = rels
        .relationships
        .iter()
        .any(|r| r.rel_type == rel_types::SLICER);
    assert!(has_slicer_rel);
}

#[test]
fn test_slicer_error_display() {
    let err = Error::SlicerNotFound {
        name: "Missing".to_string(),
    };
    assert_eq!(err.to_string(), "slicer 'Missing' not found");

    let err = Error::SlicerAlreadyExists {
        name: "Dup".to_string(),
    };
    assert_eq!(err.to_string(), "slicer 'Dup' already exists");
}

#[test]
fn test_add_table_and_get_tables() {
    let mut wb = Workbook::new();
    let table = make_table_config(&["Name", "Age", "City"]);
    wb.add_table("Sheet1", &table).unwrap();

    let tables = wb.get_tables("Sheet1").unwrap();
    assert_eq!(tables.len(), 1);
    assert_eq!(tables[0].name, "Table1");
    assert_eq!(tables[0].columns, vec!["Name", "Age", "City"]);
}

#[test]
fn test_add_table_duplicate_name() {
    let mut wb = Workbook::new();
    let table = make_table_config(&["Col"]);
    wb.add_table("Sheet1", &table).unwrap();

    let result = wb.add_table("Sheet1", &table);
    assert!(result.is_err());
    assert!(result.unwrap_err().to_string().contains("already exists"));
}

#[test]
fn test_slicer_can_be_placed_away_from_its_source_table() {
    let mut wb = Workbook::new();
    wb.new_sheet("Sheet2").unwrap();
    let table = make_table_config(&["Status"]);
    wb.add_table("Sheet2", &table).unwrap();

    let config = make_slicer_config("S1", "Status");
    wb.add_slicer("Sheet1", &config).unwrap();
    assert_eq!(wb.get_slicers("Sheet1").unwrap().len(), 1);
}

/// Checks the listing contract of a provider over `area`: row-major,
/// strictly increasing, inside the area, and every other position reads
/// as `Empty` without a formula.
fn assert_listing_contract(
    provider: &dyn crate::formula::eval::CellDataProvider,
    sheet: &str,
    area: crate::formula::eval::CellArea,
) {
    let mut listed = Vec::new();
    assert_eq!(
        provider.occupied_cells(sheet, area, &mut listed).unwrap(),
        crate::formula::eval::OccupiedCells::Listed
    );
    assert!(
        listed
            .windows(2)
            .all(|pair| (pair[0].1, pair[0].0) < (pair[1].1, pair[1].0)),
        "listing out of order: {listed:?}"
    );
    assert!(listed.iter().all(|&(col, row)| area.contains(col, row)));
    for row in area.min_row..=area.max_row {
        for col in area.min_col..=area.max_col {
            if listed
                .binary_search_by_key(&(row, col), |&(c, r)| (r, c))
                .is_err()
            {
                let value = provider.get_cell(sheet, col, row);
                assert_eq!(value, CellValue::Empty, "{sheet} {col},{row} not listed");
            }
        }
    }
}

#[test]
fn provider_results_shadow_cells_on_every_sheet_and_current_sheet() {
    use crate::formula::budget::{FormulaBudget, FormulaLimits};
    use crate::formula::eval::CellDataProvider;
    use crate::trust::Trust;

    let mut wb = Workbook::new();
    wb.new_sheet("Other").unwrap();
    for (sheet, cell, value) in [
        ("Sheet1", "A1", 1.0),
        ("Sheet1", "D4", 4.0),
        ("Other", "A5", 5.0),
    ] {
        wb.set_cell_value(sheet, cell, value).unwrap();
    }
    wb.set_cell_formula("Sheet1", "C2", "1+1").unwrap();
    wb.set_cell_formula("Other", "B3", "1+1").unwrap();
    let budget = FormulaBudget::for_calculation_with_trust(
        FormulaLimits::for_trust(Trust::Trusted),
        Trust::Trusted,
    )
    .unwrap();
    let mut provider = WorkbookCellProvider::new(&wb, "Sheet1", &budget).unwrap();
    let slot = |sheet_idx| FormulaCellSlot {
        sheet_idx,
        row_pos: 0,
        cell_pos: 0,
    };
    // Before any result, every read returns the stored value.
    assert_eq!(provider.get_cell("Sheet1", 1, 1), CellValue::Number(1.0));
    provider.push_result(slot(0), 3, 2, CellValue::Number(20.0));
    provider.push_result(slot(1), 2, 3, CellValue::Number(30.0));
    provider.push_result(slot(0), 3, 2, CellValue::Number(21.0));
    let reads = [
        ("Sheet1", 3, 2, CellValue::Number(21.0)),
        ("Sheet1", 1, 1, CellValue::Number(1.0)),
        ("Sheet1", 4, 4, CellValue::Number(4.0)),
        ("Sheet1", 2, 3, CellValue::Empty),
        ("Other", 2, 3, CellValue::Number(30.0)),
        ("Other", 1, 5, CellValue::Number(5.0)),
        ("Other", 3, 2, CellValue::Empty),
        ("Missing", 3, 2, CellValue::Error("#REF!".to_string())),
    ];
    for current in ["Sheet1", "Other", "Missing", "Sheet1"] {
        provider.set_current_sheet(current);
        for (sheet, col, row, expected) in &reads {
            assert_eq!(
                &provider.get_cell(sheet, *col, *row),
                expected,
                "{sheet} ({col}, {row}) with current sheet {current}"
            );
        }
    }
    provider.take_error().unwrap();
}

#[test]
fn occupied_cells_contract_holds() {
    use crate::formula::budget::{FormulaBudget, FormulaLimits};
    use crate::formula::eval::{CellArea, CellDataProvider as _, CellSnapshot};
    use crate::trust::Trust;

    let mut state = 0x3c6e_f372_fe94_f82b_u64;
    let mut next = move |bound: u64| {
        state ^= state << 13;
        state ^= state >> 7;
        state ^= state << 17;
        state % bound
    };
    let budget = || {
        FormulaBudget::for_calculation_with_trust(
            FormulaLimits::for_trust(Trust::Trusted),
            Trust::Trusted,
        )
        .unwrap()
    };
    for _ in 0..150 {
        let mut wb = Workbook::new();
        wb.new_sheet("Other").unwrap();
        let style = wb.add_style(&crate::style::Style::default()).unwrap();
        let mut snapshot = CellSnapshot::new("Sheet1".to_string());
        let mut formulas = Vec::new();
        for sheet in ["Sheet1", "Other"] {
            for _ in 0..next(60) {
                let (col, row) = (1 + next(20) as u32, 1 + next(30) as u32);
                let cell = crate::utils::cell_ref::coordinates_to_cell_name(col, row).unwrap();
                match next(5) {
                    0 => wb.set_cell_style(sheet, &cell, style).unwrap(),
                    1 => {
                        wb.set_cell_formula(sheet, &cell, "1+1").unwrap();
                        formulas.push((sheet, col, row));
                    }
                    2 => wb.set_cell_value(sheet, &cell, "").unwrap(),
                    _ => wb.set_cell_value(sheet, &cell, next(9) as f64).unwrap(),
                }
                let value = match next(3) {
                    0 => CellValue::Empty,
                    _ => CellValue::Number(next(9) as f64),
                };
                snapshot.set_cell(sheet, col, row, value);
            }
        }
        let (evaluate_budget, calculate_budget) = (budget(), budget());
        let mut evaluate = WorkbookCellProvider::new(&wb, "Sheet1", &evaluate_budget).unwrap();
        let mut calculate = WorkbookCellProvider::new(&wb, "Sheet1", &calculate_budget).unwrap();
        for &(sheet, col, row) in &formulas {
            let sheet_idx = wb.sheet_index(sheet).unwrap();
            let slot = FormulaCellSlot {
                sheet_idx,
                row_pos: 0,
                cell_pos: 0,
            };
            calculate.push_result(slot, col, row, CellValue::Number(2.0));
        }
        evaluate.set_current_sheet("Other");
        calculate.set_current_sheet("Other");
        for _ in 0..10 {
            let (a, b) = (1 + next(24) as u32, 1 + next(24) as u32);
            let (c, d) = (1 + next(34) as u32, 1 + next(34) as u32);
            let area = CellArea {
                min_col: a.min(b),
                max_col: a.max(b),
                min_row: c.min(d),
                max_row: c.max(d),
            };
            for sheet in ["Sheet1", "Other"] {
                assert_listing_contract(&evaluate, sheet, area);
                assert_listing_contract(&calculate, sheet, area);
            }
            for sheet in ["Sheet1", "Other", "Missing"] {
                assert_listing_contract(&snapshot, sheet, area);
            }
            // One error stands for a range of a sheet that does not exist.
            let mut listed = Vec::new();
            calculate
                .occupied_cells("Missing", area, &mut listed)
                .unwrap();
            assert_eq!(listed, [(area.min_col, area.min_row)]);
            assert_eq!(
                calculate.get_cell("Missing", area.min_col, area.min_row),
                CellValue::Error("#REF!".to_string())
            );
        }
        evaluate.take_error().unwrap();
        calculate.take_error().unwrap();
    }
}

/// A reference to a sheet that does not exist is #REF! also where SheetKit calculates
/// only references that Excel was measured with.
#[test]
fn evaluate_formula_and_calculate_all_agree_on_sheets_that_do_not_exist() {
    let mut wb = Workbook::new();
    wb.new_sheet("Jan").unwrap();
    wb.set_cell_value("Jan", "A1", 5.0).unwrap();
    for formula in ["(Jan!A1 Gone!A1)", "SUM(Gone!A1:A2)", "Gone!A1+Jan!A1"] {
        let evaluated = wb.evaluate_formula("Sheet1", formula).unwrap();
        assert_eq!(
            evaluated,
            CellValue::Error("#REF!".to_string()),
            "{formula}"
        );
        wb.set_cell_formula("Sheet1", "B1", formula).unwrap();
        wb.calculate_all().unwrap();
        match wb.get_cell_value("Sheet1", "B1").unwrap() {
            CellValue::Formula { result, .. } => assert_eq!(result, Some(Box::new(evaluated))),
            other => panic!("{formula}: {other:?}"),
        }
    }
}

/// Dynamic arrays, values, and formulas at random places of one sheet.
struct RandomSpills {
    workbook: Workbook,
    /// The first cell and the formula of every dynamic array.
    arrays: Vec<(u32, u32, String)>,
    formulas: Vec<(String, String)>,
    /// The cells with a number.
    numbers: std::collections::BTreeMap<String, f64>,
}

const SPILL_COLUMNS: u32 = 8;
const SPILL_ROWS: u32 = 9;

fn random_cell(rng: &mut crate::test_random::Rng) -> (u32, u32) {
    let col = 1 + rng.below(SPILL_COLUMNS as usize) as u32;
    (col, 1 + rng.below(SPILL_ROWS as usize) as u32)
}

fn cell_name(col: u32, row: u32) -> String {
    crate::utils::cell_ref::coordinates_to_cell_name(col, row).unwrap()
}

fn random_range(rng: &mut crate::test_random::Rng) -> String {
    let (col, row) = random_cell(rng);
    let (width, height) = (rng.below(3) as u32, rng.below(4) as u32);
    format!(
        "{}:{}",
        cell_name(col, row),
        cell_name(col + width, row + height)
    )
}

impl RandomSpills {
    /// The inputs of the sizes are in T1:T3, which nothing else reaches.
    fn new(rng: &mut crate::test_random::Rng) -> Self {
        const METADATA: &str = r#"<metadata xmlns:x="urn:x"><metadataTypes><metadataType name="XLDAPR"/></metadataTypes><futureMetadata name="XLDAPR"><bk><extLst><ext><x:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>"#;

        let mut workbook = Workbook::new();
        workbook.workbook_rels.relationships.push(Relationship {
            id: "rIdMetadata".to_string(),
            rel_type: format!(
                "{}/sheetMetadata",
                rel_types::WORKSHEET.trim_end_matches("/worksheet")
            ),
            target: "metadata.xml".to_string(),
            target_mode: None,
        });
        let part = ("xl/metadata.xml".to_string(), METADATA.as_bytes().to_vec());
        workbook.unknown_parts.push(part);
        for input in ["T1", "T2", "T3"] {
            let size = 1.0 + rng.below(4) as f64;
            workbook.set_cell_value("Sheet1", input, size).unwrap();
        }
        let mut taken = std::collections::BTreeSet::new();
        let mut arrays = Vec::new();
        let mut formulas = Vec::new();
        for _ in 0..rng.below(5) + 2 {
            let (col, row) = random_cell(rng);
            if !taken.insert((col, row)) {
                continue;
            }
            let (one, two) = (1 + rng.below(3), 1 + rng.below(3));
            let formula = match rng.below(7) {
                0 | 1 => format!("_xlfn.SEQUENCE(T{one})"),
                2 => format!("_xlfn.SEQUENCE(1,T{one})"),
                3 => format!("_xlfn.SEQUENCE(T{one},T{two})"),
                4 => format!("{}*2", random_range(rng)),
                5 => format!("_xlfn.SEQUENCE(1+COUNT({}))", random_range(rng)),
                _ => format!("_xlfn._xlws.SORT({},,-1)", random_range(rng)),
            };
            let name = cell_name(col, row);
            workbook
                .set_cell_formula("Sheet1", &name, &formula)
                .unwrap();
            let sheet = workbook.worksheet_mut("Sheet1").unwrap();
            let rows = sheet.sheet_data.rows.iter_mut();
            let mut cells = rows.flat_map(|row| row.cells.iter_mut());
            let cell = cells.find(|cell| cell.r.as_str() == name).unwrap();
            cell.update_meta(|meta| meta.cm = 1);
            let stored = cell.f.as_mut().unwrap();
            stored.t = Some("array".to_string());
            stored.reference = Some(name);
            arrays.push((col, row, formula));
        }
        for _ in 0..4 {
            let (col, row) = random_cell(rng);
            if taken.insert((col, row)) {
                let formula = match rng.below(3) {
                    0 => format!("SUM({})", random_range(rng)),
                    1 => format!("COUNT(INDIRECT(\"{}\"))", random_range(rng)),
                    _ => {
                        let (col, row) = random_cell(rng);
                        format!("{}+1", cell_name(col, row))
                    }
                };
                let name = cell_name(col, row);
                workbook
                    .set_cell_formula("Sheet1", &name, &formula)
                    .unwrap();
                formulas.push((name, formula));
            }
        }
        if rng.below(4) == 0 {
            let (col, row) = random_cell(rng);
            workbook
                .merge_cells("Sheet1", &cell_name(col, row), &cell_name(col + 1, row))
                .unwrap();
        }
        Self {
            workbook,
            arrays,
            formulas,
            numbers: Default::default(),
        }
    }

    /// Changes a size, or writes or clears a cell that has no formula.
    fn edit(&mut self, rng: &mut crate::test_random::Rng) {
        if rng.below(2) == 0 {
            let input = format!("T{}", 1 + rng.below(3));
            let size = 1.0 + rng.below(5) as f64;
            self.workbook
                .set_cell_value("Sheet1", &input, size)
                .unwrap();
            return;
        }
        let (col, row) = random_cell(rng);
        let name = cell_name(col, row);
        let is_array = self
            .arrays
            .iter()
            .any(|array| (array.0, array.1) == (col, row));
        if is_array || self.formulas.iter().any(|formula| formula.0 == name) {
            return;
        }
        let number = 100.0 + rng.below(9) as f64;
        if rng.below(2) == 0 {
            self.workbook
                .set_cell_value("Sheet1", &name, number)
                .unwrap();
            self.numbers.insert(name, number);
        } else {
            self.workbook
                .set_cell_value("Sheet1", &name, CellValue::Empty)
                .unwrap();
            self.numbers.remove(&name);
        }
    }

    fn shown(&self, name: &str) -> CellValue {
        match self.workbook.get_cell_value("Sheet1", name).unwrap() {
            CellValue::Formula { result, .. } => result.map_or(CellValue::Empty, |value| *value),
            value => value,
        }
    }

    /// The formulas and the cells, for the message of a failure.
    fn state(&self) -> String {
        let sheet = self.workbook.worksheet_ref("Sheet1").unwrap();
        let cells = sheet.sheet_data.rows.iter().flat_map(|row| &row.cells);
        let cells = cells.map(|cell| {
            let range = cell
                .f
                .as_ref()
                .and_then(|formula| formula.reference.clone());
            format!("{} {:?} {range:?}", cell.r.as_str(), cell.v)
        });
        let cells: Vec<String> = cells.collect();
        let merged = self.workbook.get_merge_cells("Sheet1").unwrap();
        let (arrays, formulas) = (&self.arrays, &self.formulas);
        format!("{arrays:?}\n{formulas:?}\n{merged:?}\n{}", cells.join("\n"))
    }

    /// Compares every cell with what its formula gives alone, and every blocked array with
    /// what is in its way. Returns how many arrays spill.
    fn check(&self, context: &str) -> usize {
        let context = &format!("{context}\n{}", self.state());
        for (name, number) in &self.numbers {
            assert_eq!(
                self.shown(name),
                CellValue::Number(*number),
                "{context}: {name}"
            );
        }
        let stored = |value: CellValue| match value {
            CellValue::Error(code) => CellValue::Error(stored_error_code(&code).to_string()),
            CellValue::Empty => CellValue::Number(0.0),
            value => value,
        };
        for (name, formula) in &self.formulas {
            let value = self.workbook.evaluate_formula("Sheet1", formula).unwrap();
            assert_eq!(
                self.shown(name),
                stored(value),
                "{context}: {name} {formula}"
            );
        }
        let merged = self.workbook.get_merge_cells("Sheet1").unwrap();
        let mut spilled = 0;
        for (col, row, formula) in &self.arrays {
            let result = self
                .workbook
                .evaluate_formula_array("Sheet1", formula)
                .unwrap();
            let cells: Vec<(String, &CellValue)> = (*row..)
                .zip(&result)
                .flat_map(|(row, values)| {
                    let cells = (*col..).zip(values);
                    cells.map(move |(col, value)| (cell_name(col, row), value))
                })
                .collect();
            let is_spilled = cells
                .iter()
                .all(|(name, value)| self.shown(name) == stored((*value).clone()));
            if is_spilled {
                spilled += usize::from(cells.len() > 1);
                continue;
            }
            let names: Vec<&str> = cells.iter().map(|cell| cell.0.as_str()).collect();
            let is_merged = merged.iter().any(|range| {
                let (first, last) = range.split_once(':').unwrap();
                names.contains(&first) || names.contains(&last)
            });
            let is_filled = names[1..]
                .iter()
                .any(|name| self.shown(name) != CellValue::Empty);
            assert!(
                self.shown(names[0]) == CellValue::Error("#VALUE!".to_string())
                    && (is_merged || is_filled),
                "{context}: {} {formula} shows {:?}, not {result:?}",
                names[0],
                self.shown(names[0])
            );
        }
        spilled
    }
}

/// After any edits, every cell shows what its formula gives for the other cells, numbers
/// that were written stay, and a second calculation changes nothing.
#[test]
fn random_dynamic_arrays_agree_with_their_cells() {
    use crate::test_random::{case_count, Rng};

    let (mut calculated, mut spilled) = (0, 0);
    let cases = case_count(400);
    for seed in 0..cases {
        let rng = &mut Rng::new(seed);
        let mut random = RandomSpills::new(rng);
        for step in 0..6 {
            let context = format!("seed {seed}, step {step}");
            let xml = |workbook: &Workbook| {
                let sheet = workbook.worksheet_ref("Sheet1").unwrap();
                format!("{:?}", sheet.sheet_data)
            };
            let before = xml(&random.workbook);
            match random.workbook.calculate_all() {
                Ok(()) => {
                    calculated += 1;
                    spilled += random.check(&context);
                    let once = xml(&random.workbook);
                    random.workbook.calculate_all().unwrap();
                    assert_eq!(xml(&random.workbook), once, "{context}");
                }
                Err(Error::CircularReference { .. }) => {
                    assert_eq!(xml(&random.workbook), before, "{context}");
                }
                Err(error) => panic!("{context}: {error}"),
            }
            random.edit(rng);
        }
    }
    assert!(calculated > cases * 2, "{calculated} of {cases} cases");
    assert!(spilled as u64 > cases * 3, "{spilled} of {cases} cases");
}
