use super::*;
use crate::workbook::open_options::{OpenOptions, ReadMode};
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

fn with_unrelated_vml_shape(vml: Vec<u8>) -> Vec<u8> {
    let mut vml = String::from_utf8(vml).unwrap();
    let close_pos = vml.rfind("</xml>").unwrap();
    vml.insert_str(
        close_pos,
        " <v:shape id=\"unrelated-shape\" type=\"#_x0000_t75\">\n\
              <x:ClientData ObjectType=\"Pict\"/>\n\
             </v:shape>\n",
    );
    vml.into_bytes()
}

#[test]
fn test_workbook_add_data_validation() {
    let mut wb = Workbook::new();
    let config =
        crate::validation::DataValidationConfig::dropdown("A1:A100", &["Yes", "No", "Maybe"]);
    wb.add_data_validation("Sheet1", &config).unwrap();

    let validations = wb.get_data_validations("Sheet1").unwrap();
    assert_eq!(validations.len(), 1);
    assert_eq!(validations[0].sqref, "A1:A100");
}

#[test]
fn test_workbook_remove_data_validation() {
    let mut wb = Workbook::new();
    let config1 = crate::validation::DataValidationConfig::dropdown("A1:A100", &["Yes", "No"]);
    let config2 = crate::validation::DataValidationConfig::whole_number("B1:B100", 1, 100);
    wb.add_data_validation("Sheet1", &config1).unwrap();
    wb.add_data_validation("Sheet1", &config2).unwrap();

    wb.remove_data_validation("Sheet1", "A1:A100").unwrap();

    let validations = wb.get_data_validations("Sheet1").unwrap();
    assert_eq!(validations.len(), 1);
    assert_eq!(validations[0].sqref, "B1:B100");
}

#[test]
fn test_workbook_data_validation_sheet_not_found() {
    let mut wb = Workbook::new();
    let config = crate::validation::DataValidationConfig::dropdown("A1:A100", &["Yes", "No"]);
    let result = wb.add_data_validation("NoSheet", &config);
    assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
}

#[test]
fn test_workbook_data_validation_roundtrip() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("validation_roundtrip.xlsx");

    let mut wb = Workbook::new();
    let config =
        crate::validation::DataValidationConfig::dropdown("A1:A50", &["Red", "Blue", "Green"]);
    wb.add_data_validation("Sheet1", &config).unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let validations = wb2.get_data_validations("Sheet1").unwrap();
    assert_eq!(validations.len(), 1);
    assert_eq!(validations[0].sqref, "A1:A50");
    assert_eq!(
        validations[0].validation_type,
        crate::validation::ValidationType::List
    );
}

#[test]
fn test_workbook_add_comment() {
    let mut wb = Workbook::new();
    let config = crate::comment::CommentConfig {
        cell: "A1".to_string(),
        author: "Alice".to_string(),
        text: "Test comment".to_string(),
    };
    wb.add_comment("Sheet1", &config).unwrap();

    let comments = wb.get_comments("Sheet1").unwrap();
    assert_eq!(comments.len(), 1);
    assert_eq!(comments[0].cell, "A1");
    assert_eq!(comments[0].author, "Alice");
    assert_eq!(comments[0].text, "Test comment");
}

#[test]
fn test_workbook_remove_comment() {
    let mut wb = Workbook::new();
    let config = crate::comment::CommentConfig {
        cell: "A1".to_string(),
        author: "Alice".to_string(),
        text: "Test comment".to_string(),
    };
    wb.add_comment("Sheet1", &config).unwrap();
    wb.remove_comment("Sheet1", "A1").unwrap();

    let comments = wb.get_comments("Sheet1").unwrap();
    assert!(comments.is_empty());
}

#[test]
fn test_remove_missing_comment_preserves_clean_worksheet_bytes() {
    let mut workbook = Workbook::new();
    workbook
        .add_comment(
            "Sheet1",
            &crate::comment::CommentConfig {
                cell: "A1".to_string(),
                author: "Author".to_string(),
                text: "Existing comment".to_string(),
            },
        )
        .unwrap();
    let original = workbook.save_to_buffer().unwrap();
    let options = OpenOptions::new().read_mode(ReadMode::Eager);
    let mut opened = Workbook::open_from_buffer_with_options(&original, &options).unwrap();
    let sheet_path = "xl/worksheets/sheet1.xml";
    let vml_path = "xl/drawings/vmlDrawing1.vml";
    let rels_path = "xl/worksheets/_rels/sheet1.xml.rels";
    let raw_sheet = zip_part(&original, sheet_path);
    let raw_vml = zip_part(&original, vml_path);
    let raw_rels = zip_part(&original, rels_path);

    opened.remove_comment("Sheet1", "B2").unwrap();
    let saved = opened.save_to_buffer().unwrap();

    assert!(!opened.is_sheet_dirty(0));
    assert_eq!(zip_part(&saved, sheet_path), raw_sheet);
    assert_eq!(zip_part(&saved, vml_path), raw_vml);
    assert_eq!(zip_part(&saved, rels_path), raw_rels);
    assert_eq!(zip_entry_count(&saved, vml_path), 1);
}

#[test]
fn test_workbook_multiple_comments() {
    let mut wb = Workbook::new();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Alice".to_string(),
            text: "First".to_string(),
        },
    )
    .unwrap();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "B2".to_string(),
            author: "Bob".to_string(),
            text: "Second".to_string(),
        },
    )
    .unwrap();

    let comments = wb.get_comments("Sheet1").unwrap();
    assert_eq!(comments.len(), 2);
}

#[test]
fn test_workbook_comment_sheet_not_found() {
    let mut wb = Workbook::new();
    let config = crate::comment::CommentConfig {
        cell: "A1".to_string(),
        author: "Alice".to_string(),
        text: "Test".to_string(),
    };
    let result = wb.add_comment("NoSheet", &config);
    assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
}

#[test]
fn test_workbook_comment_roundtrip() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("comment_roundtrip.xlsx");

    let mut wb = Workbook::new();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Author".to_string(),
            text: "A saved comment".to_string(),
        },
    )
    .unwrap();
    wb.save(&path).unwrap();

    // Verify the comments XML was written to the ZIP.
    let file = std::fs::File::open(&path).unwrap();
    let mut archive = zip::ZipArchive::new(file).unwrap();
    assert!(
        archive.by_name("xl/comments1.xml").is_ok(),
        "comments1.xml should be present in the ZIP"
    );
}

#[test]
fn test_workbook_comment_roundtrip_open() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("comment_roundtrip_open.xlsx");

    let mut wb = Workbook::new();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Author".to_string(),
            text: "Persist me".to_string(),
        },
    )
    .unwrap();
    wb.save(&path).unwrap();

    let mut wb2 = Workbook::open(&path).unwrap();
    let comments = wb2.get_comments("Sheet1").unwrap();
    assert_eq!(comments.len(), 1);
    assert_eq!(comments[0].cell, "A1");
    assert_eq!(comments[0].author, "Author");
    assert_eq!(comments[0].text, "Persist me");
}

#[test]
fn test_workbook_comment_produces_vml_part() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("comment_vml.xlsx");

    let mut wb = Workbook::new();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "B3".to_string(),
            author: "Tester".to_string(),
            text: "VML check".to_string(),
        },
    )
    .unwrap();
    wb.save(&path).unwrap();

    let file = std::fs::File::open(&path).unwrap();
    let mut archive = zip::ZipArchive::new(file).unwrap();
    assert!(
        archive.by_name("xl/drawings/vmlDrawing1.vml").is_ok(),
        "vmlDrawing1.vml should be present in the ZIP"
    );

    // Verify the VML content references the correct cell.
    let mut vml_data = Vec::new();
    archive
        .by_name("xl/drawings/vmlDrawing1.vml")
        .unwrap()
        .read_to_end(&mut vml_data)
        .unwrap();
    let vml_str = String::from_utf8(vml_data).unwrap();
    assert!(vml_str.contains("<x:Row>2</x:Row>"));
    assert!(vml_str.contains("<x:Column>1</x:Column>"));
    assert!(vml_str.contains("ObjectType=\"Note\""));
}

#[test]
fn test_workbook_comment_vml_roundtrip_open() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("comment_vml_roundtrip.xlsx");

    let mut wb = Workbook::new();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Author".to_string(),
            text: "Roundtrip VML".to_string(),
        },
    )
    .unwrap();
    wb.save(&path).unwrap();

    // Reopen and re-save.
    let wb2 = Workbook::open(&path).unwrap();
    let path2 = dir.path().join("comment_vml_roundtrip2.xlsx");
    wb2.save(&path2).unwrap();

    // Verify VML part is preserved through the round-trip.
    let file = std::fs::File::open(&path2).unwrap();
    let mut archive = zip::ZipArchive::new(file).unwrap();
    assert!(archive.by_name("xl/drawings/vmlDrawing1.vml").is_ok());

    // Comments should still be readable.
    let mut wb3 = Workbook::open(&path2).unwrap();
    let comments = wb3.get_comments("Sheet1").unwrap();
    assert_eq!(comments.len(), 1);
    assert_eq!(comments[0].text, "Roundtrip VML");
}

#[test]
fn test_lazy_vml_mutations_preserve_comments_controls_and_unrelated_shapes() {
    use crate::workbook::aux::AuxCategory;

    let mut original = Workbook::new();
    original
        .add_comment(
            "Sheet1",
            &crate::comment::CommentConfig {
                cell: "A1".to_string(),
                author: "Author".to_string(),
                text: "Existing comment".to_string(),
            },
        )
        .unwrap();
    original
        .add_form_control(
            "Sheet1",
            crate::control::FormControlConfig::button("C1", "Existing control"),
        )
        .unwrap();
    let source = original.save_to_buffer().unwrap();

    let options = OpenOptions::new().read_mode(ReadMode::Lazy);
    let mut opened = Workbook::open_from_buffer_with_options(&source, &options).unwrap();
    let vml_path = "xl/drawings/vmlDrawing1.vml";
    let vml = opened
        .deferred_parts
        .remove_path(AuxCategory::Vml, vml_path)
        .unwrap();
    assert!(opened
        .deferred_parts
        .insert(vml_path.to_string(), with_unrelated_vml_shape(vml)));

    opened
        .add_comment(
            "Sheet1",
            &crate::comment::CommentConfig {
                cell: "B2".to_string(),
                author: "Author".to_string(),
                text: "Added comment".to_string(),
            },
        )
        .unwrap();
    opened
        .add_form_control(
            "Sheet1",
            crate::control::FormControlConfig::checkbox("D2", "Added control"),
        )
        .unwrap();

    let saved = opened.save_to_buffer().unwrap();
    let vml = String::from_utf8(zip_part(&saved, vml_path)).unwrap();
    assert!(vml.contains("id=\"unrelated-shape\""));
    assert_eq!(vml.matches("ObjectType=\"Note\"").count(), 2);
    assert_eq!(vml.matches("ObjectType=\"Button\"").count(), 1);
    assert_eq!(vml.matches("ObjectType=\"Checkbox\"").count(), 1);
    assert_eq!(zip_entry_count(&saved, vml_path), 1);
    assert_eq!(
        zip_entry_count(&saved, "xl/worksheets/_rels/sheet1.xml.rels"),
        1
    );

    let mut reopened = Workbook::open_from_buffer_with_options(&saved, &options).unwrap();
    assert_eq!(reopened.get_comments("Sheet1").unwrap().len(), 2);
    assert_eq!(reopened.get_form_controls("Sheet1").unwrap().len(), 2);
}

#[test]
fn test_lazy_form_control_mutation_preserves_custom_dimensions_and_style() {
    use crate::workbook::aux::AuxCategory;

    let mut original = Workbook::new();
    let mut button = crate::control::FormControlConfig::button("B2", "Custom");
    button.width = Some(200.0);
    button.height = Some(40.0);
    button.three_d = Some(false);
    original.add_form_control("Sheet1", button).unwrap();
    let source = original.save_to_buffer().unwrap();

    let options = OpenOptions::new().read_mode(ReadMode::Lazy);
    let mut opened = Workbook::open_from_buffer_with_options(&source, &options).unwrap();
    let vml_path = "xl/drawings/vmlDrawing1.vml";
    let vml = opened
        .deferred_parts
        .remove_path(AuxCategory::Vml, vml_path)
        .unwrap();
    let vml = String::from_utf8(vml)
        .unwrap()
        .replace(
            "<x:Anchor>1, 15, 1, 10, 5, 186, 3, 181</x:Anchor>",
            "<x:Anchor>1, 100, 1, 50, 5, 200, 3, 200</x:Anchor>",
        )
        .replace(
            "<v:fill color2=\"buttonFace\" o:detectmouseclick=\"t\"/>",
            "<v:fill color2=\"buttonFace\" o:detectmouseclick=\"t\" opacity=\"50%\"/>",
        );
    assert!(opened
        .deferred_parts
        .insert(vml_path.to_string(), vml.into_bytes()));
    let (_, control_property) = opened
        .unknown_parts
        .iter_mut()
        .find(|(path, _)| path.starts_with("xl/ctrlProps/ctrlProp"))
        .unwrap();
    *control_property = String::from_utf8(control_property.clone())
        .unwrap()
        .replace(
            "<x14:formControlPr ",
            "<x14:formControlPr customFlag=\"keep\" ",
        )
        .into_bytes();
    opened
        .add_form_control(
            "Sheet1",
            crate::control::FormControlConfig::checkbox("D2", "Added"),
        )
        .unwrap();
    let saved = opened.save_to_buffer().unwrap();
    let vml = String::from_utf8(zip_part(&saved, vml_path)).unwrap();
    let controls = crate::control::parse_form_control_configs(&vml);

    assert_eq!(controls.len(), 2);
    assert!(vml.contains("<x:Anchor>1, 100, 1, 50, 5, 200, 3, 200</x:Anchor>"));
    assert!(vml.contains("opacity=\"50%\""));
    assert_eq!(controls[0].three_d, Some(false));
    assert!(vml.contains("<x:NoThreeD/>"));
    let control_property =
        String::from_utf8(zip_part(&saved, "xl/ctrlProps/ctrlProp1.xml")).unwrap();
    assert!(control_property.contains("customFlag=\"keep\""));
}

#[test]
fn test_workbook_comment_vml_legacy_drawing_ref() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("comment_vml_legacy_ref.xlsx");

    let mut wb = Workbook::new();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "C5".to_string(),
            author: "Author".to_string(),
            text: "Legacy drawing test".to_string(),
        },
    )
    .unwrap();
    wb.save(&path).unwrap();

    // Verify the worksheet XML contains a legacyDrawing element.
    let file = std::fs::File::open(&path).unwrap();
    let mut archive = zip::ZipArchive::new(file).unwrap();
    let mut ws_data = Vec::new();
    archive
        .by_name("xl/worksheets/sheet1.xml")
        .unwrap()
        .read_to_end(&mut ws_data)
        .unwrap();
    let ws_str = String::from_utf8(ws_data).unwrap();
    assert!(
        ws_str.contains("legacyDrawing"),
        "worksheet should contain legacyDrawing element"
    );
}

#[test]
fn test_workbook_comment_vml_cleanup_on_last_remove() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("comment_vml_cleanup.xlsx");

    let mut wb = Workbook::new();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Author".to_string(),
            text: "Will be removed".to_string(),
        },
    )
    .unwrap();
    wb.remove_comment("Sheet1", "A1").unwrap();
    wb.save(&path).unwrap();

    // Verify no VML part when all comments are removed.
    let file = std::fs::File::open(&path).unwrap();
    let mut archive = zip::ZipArchive::new(file).unwrap();
    assert!(
        archive.by_name("xl/drawings/vmlDrawing1.vml").is_err(),
        "vmlDrawing1.vml should not be present when there are no comments"
    );
}

#[test]
fn test_workbook_multiple_comments_vml() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("multi_comment_vml.xlsx");

    let mut wb = Workbook::new();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "A1".to_string(),
            author: "Alice".to_string(),
            text: "First".to_string(),
        },
    )
    .unwrap();
    wb.add_comment(
        "Sheet1",
        &crate::comment::CommentConfig {
            cell: "D10".to_string(),
            author: "Bob".to_string(),
            text: "Second".to_string(),
        },
    )
    .unwrap();
    wb.save(&path).unwrap();

    let file = std::fs::File::open(&path).unwrap();
    let mut archive = zip::ZipArchive::new(file).unwrap();
    let mut vml_data = Vec::new();
    archive
        .by_name("xl/drawings/vmlDrawing1.vml")
        .unwrap()
        .read_to_end(&mut vml_data)
        .unwrap();
    let vml_str = String::from_utf8(vml_data).unwrap();
    // Should have two shapes.
    assert!(vml_str.contains("_x0000_s1025"));
    assert!(vml_str.contains("_x0000_s1026"));
}

#[test]
fn test_workbook_set_auto_filter() {
    let mut wb = Workbook::new();
    wb.set_auto_filter("Sheet1", "A1:D10").unwrap();

    let ws = wb.worksheet_ref("Sheet1").unwrap();
    assert!(ws.auto_filter.is_some());
    assert_eq!(ws.auto_filter.as_ref().unwrap().reference, "A1:D10");
}

#[test]
fn test_workbook_remove_auto_filter() {
    let mut wb = Workbook::new();
    wb.set_auto_filter("Sheet1", "A1:D10").unwrap();
    wb.remove_auto_filter("Sheet1").unwrap();

    let ws = wb.worksheet_ref("Sheet1").unwrap();
    assert!(ws.auto_filter.is_none());
}

#[test]
fn test_workbook_auto_filter_sheet_not_found() {
    let mut wb = Workbook::new();
    let result = wb.set_auto_filter("NoSheet", "A1:D10");
    assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
}

#[test]
fn test_workbook_auto_filter_roundtrip() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("autofilter_roundtrip.xlsx");

    let mut wb = Workbook::new();
    wb.set_auto_filter("Sheet1", "A1:C50").unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let ws = wb2.worksheet_ref("Sheet1").unwrap();
    assert!(ws.auto_filter.is_some());
    assert_eq!(ws.auto_filter.as_ref().unwrap().reference, "A1:C50");
}

#[test]
fn test_protect_unprotect_workbook() {
    let mut wb = Workbook::new();
    assert!(!wb.is_workbook_protected());

    wb.protect_workbook(crate::protection::WorkbookProtectionConfig {
        password: None,
        lock_structure: true,
        lock_windows: false,
        lock_revision: false,
    });
    assert!(wb.is_workbook_protected());

    wb.unprotect_workbook();
    assert!(!wb.is_workbook_protected());
}

#[test]
fn test_protect_workbook_with_password() {
    let mut wb = Workbook::new();
    wb.protect_workbook(crate::protection::WorkbookProtectionConfig {
        password: Some("secret".to_string()),
        lock_structure: true,
        lock_windows: false,
        lock_revision: false,
    });

    let prot = wb.workbook_xml.workbook_protection.as_ref().unwrap();
    assert!(prot.workbook_password.is_some());
    let hash_str = prot.workbook_password.as_ref().unwrap();
    // Should be a 4-character uppercase hex string
    assert_eq!(hash_str.len(), 4);
    assert!(hash_str.chars().all(|c| c.is_ascii_hexdigit()));
    assert_eq!(prot.lock_structure, Some(true));
}

#[test]
fn test_protect_workbook_structure_only() {
    let mut wb = Workbook::new();
    wb.protect_workbook(crate::protection::WorkbookProtectionConfig {
        password: None,
        lock_structure: true,
        lock_windows: false,
        lock_revision: false,
    });

    let prot = wb.workbook_xml.workbook_protection.as_ref().unwrap();
    assert!(prot.workbook_password.is_none());
    assert_eq!(prot.lock_structure, Some(true));
    assert!(prot.lock_windows.is_none());
    assert!(prot.lock_revision.is_none());
}

#[test]
fn test_protect_workbook_save_roundtrip() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("protected.xlsx");

    let mut wb = Workbook::new();
    wb.protect_workbook(crate::protection::WorkbookProtectionConfig {
        password: Some("hello".to_string()),
        lock_structure: true,
        lock_windows: true,
        lock_revision: false,
    });
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert!(wb2.is_workbook_protected());
    let prot = wb2.workbook_xml.workbook_protection.as_ref().unwrap();
    assert!(prot.workbook_password.is_some());
    assert_eq!(prot.lock_structure, Some(true));
    assert_eq!(prot.lock_windows, Some(true));
}

#[test]
fn test_is_workbook_protected() {
    let wb = Workbook::new();
    assert!(!wb.is_workbook_protected());

    let mut wb2 = Workbook::new();
    wb2.protect_workbook(crate::protection::WorkbookProtectionConfig {
        password: None,
        lock_structure: false,
        lock_windows: false,
        lock_revision: false,
    });
    // Even with no locks, the protection element is present
    assert!(wb2.is_workbook_protected());
}

#[test]
fn test_unprotect_already_unprotected() {
    let mut wb = Workbook::new();
    assert!(!wb.is_workbook_protected());
    // Should be a no-op, not panic
    wb.unprotect_workbook();
    assert!(!wb.is_workbook_protected());
}

#[test]
fn test_set_and_get_external_hyperlink() {
    use crate::hyperlink::HyperlinkType;

    let mut wb = Workbook::new();
    wb.set_cell_hyperlink(
        "Sheet1",
        "A1",
        HyperlinkType::External("https://example.com".to_string()),
        Some("Example"),
        Some("Visit Example"),
    )
    .unwrap();

    let info = wb.get_cell_hyperlink("Sheet1", "A1").unwrap().unwrap();
    assert_eq!(
        info.link_type,
        HyperlinkType::External("https://example.com".to_string())
    );
    assert_eq!(info.display, Some("Example".to_string()));
    assert_eq!(info.tooltip, Some("Visit Example".to_string()));
}

#[test]
fn test_set_and_get_internal_hyperlink() {
    use crate::hyperlink::HyperlinkType;

    let mut wb = Workbook::new();
    wb.new_sheet("Data").unwrap();
    wb.set_cell_hyperlink(
        "Sheet1",
        "B2",
        HyperlinkType::Internal("Data!A1".to_string()),
        Some("Go to Data"),
        None,
    )
    .unwrap();

    let info = wb.get_cell_hyperlink("Sheet1", "B2").unwrap().unwrap();
    assert_eq!(
        info.link_type,
        HyperlinkType::Internal("Data!A1".to_string())
    );
    assert_eq!(info.display, Some("Go to Data".to_string()));
}

#[test]
fn test_set_and_get_email_hyperlink() {
    use crate::hyperlink::HyperlinkType;

    let mut wb = Workbook::new();
    wb.set_cell_hyperlink(
        "Sheet1",
        "C3",
        HyperlinkType::Email("mailto:user@example.com".to_string()),
        None,
        None,
    )
    .unwrap();

    let info = wb.get_cell_hyperlink("Sheet1", "C3").unwrap().unwrap();
    assert_eq!(
        info.link_type,
        HyperlinkType::Email("mailto:user@example.com".to_string())
    );
}

#[test]
fn test_delete_hyperlink_via_workbook() {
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

    wb.delete_cell_hyperlink("Sheet1", "A1").unwrap();

    let info = wb.get_cell_hyperlink("Sheet1", "A1").unwrap();
    assert!(info.is_none());
}

#[test]
fn test_whole_column_conditional_format_round_trips_and_deletes() {
    use crate::conditional::{ConditionalFormatRule, ConditionalFormatType};

    let rule = ConditionalFormatRule {
        rule_type: ConditionalFormatType::ContainsText {
            text: "x".to_string(),
        },
        format: None,
        priority: None,
        stop_if_true: false,
    };
    let mut wb = Workbook::new();
    wb.set_conditional_format("Sheet1", "A:A", std::slice::from_ref(&rule))
        .unwrap();
    wb.set_conditional_format("Sheet1", "2:2", std::slice::from_ref(&rule))
        .unwrap();
    // A block written by another producer in the short form.
    wb.worksheet_mut_by_index(0)
        .unwrap()
        .conditional_formatting
        .push(sheetkit_xml::worksheet::ConditionalFormatting {
            sqref: "C:C".to_string(),
            cf_rules: vec![],
            ..Default::default()
        });
    let buffer = wb.save_to_buffer().unwrap();

    for mode in [ReadMode::Eager, ReadMode::Lazy] {
        let options = OpenOptions::new().read_mode(mode);
        let mut wb = Workbook::open_from_buffer_with_options(&buffer, &options).unwrap();
        let sqrefs: Vec<String> = wb
            .get_conditional_formats("Sheet1")
            .unwrap()
            .into_iter()
            .map(|(sqref, _)| sqref)
            .collect();
        assert_eq!(sqrefs, vec!["A1:A1048576", "A2:XFD2", "C:C"]);
        wb.delete_conditional_format("Sheet1", "A:A").unwrap();
        wb.delete_conditional_format("Sheet1", "C:C").unwrap();
        wb.delete_conditional_format("Sheet1", "A2:XFD2").unwrap();
        assert!(wb.get_conditional_formats("Sheet1").unwrap().is_empty());
    }
}

#[test]
fn test_hyperlink_references_are_normalized_through_save() {
    use crate::hyperlink::HyperlinkType;

    let mut wb = Workbook::new();
    let link = HyperlinkType::External("https://example.com".to_string());
    wb.set_cell_hyperlink("Sheet1", "$b$2", link.clone(), None, None)
        .unwrap();
    let buffer = wb.save_to_buffer().unwrap();
    let sheet = String::from_utf8(zip_part(&buffer, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(sheet.contains("ref=\"B2\""), "{sheet}");
    let mut wb = Workbook::open_from_buffer(&buffer).unwrap();
    let info = wb.get_cell_hyperlink("Sheet1", "b2").unwrap().unwrap();
    assert_eq!(info.link_type, link);
    wb.delete_cell_hyperlink("Sheet1", "B$2").unwrap();
    assert!(wb.get_cell_hyperlink("Sheet1", "B2").unwrap().is_none());
}

#[test]
fn test_hyperlink_roundtrip_save_open() {
    use crate::hyperlink::HyperlinkType;

    let dir = TempDir::new().unwrap();
    let path = dir.path().join("hyperlink.xlsx");

    let mut wb = Workbook::new();
    wb.set_cell_hyperlink(
        "Sheet1",
        "A1",
        HyperlinkType::External("https://rust-lang.org".to_string()),
        Some("Rust"),
        Some("Rust Homepage"),
    )
    .unwrap();
    wb.set_cell_hyperlink(
        "Sheet1",
        "B1",
        HyperlinkType::Internal("Sheet1!C1".to_string()),
        Some("Go to C1"),
        None,
    )
    .unwrap();
    wb.set_cell_hyperlink(
        "Sheet1",
        "C1",
        HyperlinkType::Email("mailto:hello@example.com".to_string()),
        Some("Email"),
        None,
    )
    .unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();

    // External link roundtrip.
    let a1 = wb2.get_cell_hyperlink("Sheet1", "A1").unwrap().unwrap();
    assert_eq!(
        a1.link_type,
        HyperlinkType::External("https://rust-lang.org".to_string())
    );
    assert_eq!(a1.display, Some("Rust".to_string()));
    assert_eq!(a1.tooltip, Some("Rust Homepage".to_string()));

    // Internal link roundtrip.
    let b1 = wb2.get_cell_hyperlink("Sheet1", "B1").unwrap().unwrap();
    assert_eq!(
        b1.link_type,
        HyperlinkType::Internal("Sheet1!C1".to_string())
    );
    assert_eq!(b1.display, Some("Go to C1".to_string()));

    // Email link roundtrip.
    let c1 = wb2.get_cell_hyperlink("Sheet1", "C1").unwrap().unwrap();
    assert_eq!(
        c1.link_type,
        HyperlinkType::Email("mailto:hello@example.com".to_string())
    );
    assert_eq!(c1.display, Some("Email".to_string()));
}

#[test]
fn test_hyperlink_on_nonexistent_sheet() {
    use crate::hyperlink::HyperlinkType;

    let mut wb = Workbook::new();
    let result = wb.set_cell_hyperlink(
        "NoSheet",
        "A1",
        HyperlinkType::External("https://example.com".to_string()),
        None,
        None,
    );
    assert!(result.is_err());
}

#[test]
fn test_set_defined_name_workbook_scope() {
    let mut wb = Workbook::new();
    wb.set_defined_name("SalesData", "Sheet1!$A$1:$D$10", None, None)
        .unwrap();

    let info = wb.get_defined_name("SalesData", None).unwrap().unwrap();
    assert_eq!(info.name, "SalesData");
    assert_eq!(info.value, "Sheet1!$A$1:$D$10");
    assert_eq!(info.scope, crate::defined_names::DefinedNameScope::Workbook);
    assert!(info.comment.is_none());
}

#[test]
fn test_set_defined_name_sheet_scope() {
    let mut wb = Workbook::new();
    wb.set_defined_name("LocalRange", "Sheet1!$B$2:$C$5", Some("Sheet1"), None)
        .unwrap();

    let info = wb
        .get_defined_name("LocalRange", Some("Sheet1"))
        .unwrap()
        .unwrap();
    assert_eq!(info.name, "LocalRange");
    assert_eq!(info.value, "Sheet1!$B$2:$C$5");
    assert_eq!(info.scope, crate::defined_names::DefinedNameScope::Sheet(0));
}

#[test]
fn test_update_existing_defined_name() {
    let mut wb = Workbook::new();
    wb.set_defined_name("DataRange", "Sheet1!$A$1:$A$10", None, None)
        .unwrap();

    wb.set_defined_name("DataRange", "Sheet1!$A$1:$A$50", None, Some("Updated"))
        .unwrap();

    let all = wb.get_all_defined_names();
    assert_eq!(all.len(), 1, "should not duplicate the entry");
    assert_eq!(all[0].value, "Sheet1!$A$1:$A$50");
    assert_eq!(all[0].comment, Some("Updated".to_string()));
}

#[test]
fn test_get_all_defined_names() {
    let mut wb = Workbook::new();
    wb.new_sheet("Sheet2").unwrap();

    wb.set_defined_name("Alpha", "Sheet1!$A$1", None, None)
        .unwrap();
    wb.set_defined_name("Beta", "Sheet1!$B$1", Some("Sheet1"), None)
        .unwrap();
    wb.set_defined_name("Gamma", "Sheet2!$C$1", Some("Sheet2"), None)
        .unwrap();

    let all = wb.get_all_defined_names();
    assert_eq!(all.len(), 3);
    assert_eq!(all[0].name, "Alpha");
    assert_eq!(all[1].name, "Beta");
    assert_eq!(all[2].name, "Gamma");
}

#[test]
fn test_delete_defined_name() {
    let mut wb = Workbook::new();
    wb.set_defined_name("ToDelete", "Sheet1!$A$1", None, None)
        .unwrap();
    assert!(wb.get_defined_name("ToDelete", None).unwrap().is_some());

    wb.delete_defined_name("ToDelete", None).unwrap();
    assert!(wb.get_defined_name("ToDelete", None).unwrap().is_none());
}

#[test]
fn test_delete_nonexistent_defined_name_returns_error() {
    let mut wb = Workbook::new();
    let result = wb.delete_defined_name("Ghost", None);
    assert!(result.is_err());
    assert!(result.unwrap_err().to_string().contains("Ghost"));
}

#[test]
fn test_defined_name_sheet_scope_requires_existing_sheet() {
    let mut wb = Workbook::new();
    let result = wb.set_defined_name("TestName", "Sheet1!$A$1", Some("NonExistent"), None);
    assert!(result.is_err());
    assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
}

#[test]
fn test_defined_name_roundtrip() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("defined_names.xlsx");

    let mut wb = Workbook::new();
    wb.set_defined_name("Revenue", "Sheet1!$E$1:$E$100", None, Some("Total revenue"))
        .unwrap();
    wb.set_defined_name("LocalName", "Sheet1!$A$1", Some("Sheet1"), None)
        .unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let all = wb2.get_all_defined_names();
    assert_eq!(all.len(), 2);
    assert_eq!(all[0].name, "Revenue");
    assert_eq!(all[0].value, "Sheet1!$E$1:$E$100");
    assert_eq!(all[0].comment, Some("Total revenue".to_string()));
    assert_eq!(all[1].name, "LocalName");
    assert_eq!(all[1].value, "Sheet1!$A$1");
    assert_eq!(
        all[1].scope,
        crate::defined_names::DefinedNameScope::Sheet(0)
    );
}

#[test]
fn test_protect_sheet_via_workbook() {
    let mut wb = Workbook::new();
    let config = crate::sheet::SheetProtectionConfig::default();
    wb.protect_sheet("Sheet1", &config).unwrap();

    assert!(wb.is_sheet_protected("Sheet1").unwrap());
}

#[test]
fn test_unprotect_sheet_via_workbook() {
    let mut wb = Workbook::new();
    let config = crate::sheet::SheetProtectionConfig::default();
    wb.protect_sheet("Sheet1", &config).unwrap();
    assert!(wb.is_sheet_protected("Sheet1").unwrap());

    wb.unprotect_sheet("Sheet1").unwrap();
    assert!(!wb.is_sheet_protected("Sheet1").unwrap());
}

#[test]
fn test_protect_sheet_nonexistent_returns_error() {
    let mut wb = Workbook::new();
    let config = crate::sheet::SheetProtectionConfig::default();
    let result = wb.protect_sheet("NoSuchSheet", &config);
    assert!(result.is_err());
    assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
}

#[test]
fn test_is_sheet_protected_nonexistent_returns_error() {
    let wb = Workbook::new();
    let result = wb.is_sheet_protected("NoSuchSheet");
    assert!(result.is_err());
}

#[test]
fn test_protect_sheet_with_password_and_permissions() {
    let mut wb = Workbook::new();
    let config = crate::sheet::SheetProtectionConfig {
        password: Some("secret".to_string()),
        format_cells: true,
        insert_rows: true,
        sort: true,
        ..crate::sheet::SheetProtectionConfig::default()
    };
    wb.protect_sheet("Sheet1", &config).unwrap();
    assert!(wb.is_sheet_protected("Sheet1").unwrap());
}

#[test]
fn test_sheet_protection_roundtrip() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("sheet_protection.xlsx");

    let mut wb = Workbook::new();
    let config = crate::sheet::SheetProtectionConfig {
        password: Some("pass".to_string()),
        format_cells: true,
        ..crate::sheet::SheetProtectionConfig::default()
    };
    wb.protect_sheet("Sheet1", &config).unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert!(wb2.is_sheet_protected("Sheet1").unwrap());
}

#[test]
fn test_add_table() {
    use crate::table::{TableColumn, TableConfig};

    let mut wb = Workbook::new();
    let config = TableConfig {
        name: "Sales".to_string(),
        display_name: "Sales".to_string(),
        range: "A1:C5".to_string(),
        columns: vec![
            TableColumn {
                name: "Product".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            },
            TableColumn {
                name: "Quantity".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            },
            TableColumn {
                name: "Price".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            },
        ],
        show_header_row: true,
        style_name: Some("TableStyleMedium2".to_string()),
        auto_filter: true,
        ..TableConfig::default()
    };
    wb.add_table("Sheet1", &config).unwrap();

    let tables = wb.get_tables("Sheet1").unwrap();
    assert_eq!(tables.len(), 1);
    assert_eq!(tables[0].name, "Sales");
    assert_eq!(tables[0].display_name, "Sales");
    assert_eq!(tables[0].range, "A1:C5");
    assert_eq!(tables[0].columns, vec!["Product", "Quantity", "Price"]);
    assert!(tables[0].auto_filter);
    assert!(tables[0].show_header_row);
    assert_eq!(tables[0].style_name, Some("TableStyleMedium2".to_string()));
}

#[test]
fn test_add_table_skips_unknown_and_content_type_reserved_paths() {
    use crate::table::{TableColumn, TableConfig};

    let mut wb = Workbook::new();
    wb.unknown_parts
        .push(("xl/tables/table1.xml".to_string(), b"opaque".to_vec()));
    wb.content_types.overrides.push(ContentTypeOverride {
        part_name: "/xl/tables/table2.xml".to_string(),
        content_type: mime_types::TABLE.to_string(),
    });
    wb.add_table(
        "Sheet1",
        &TableConfig {
            name: "ReservedSafe".to_string(),
            display_name: "ReservedSafe".to_string(),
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

    assert_eq!(wb.tables[0].0, "xl/tables/table3.xml");
}

#[test]
fn test_add_table_duplicate_name_error() {
    use crate::table::{TableColumn, TableConfig};

    let mut wb = Workbook::new();
    let config = TableConfig {
        name: "TestTable1".to_string(),
        display_name: "TestTable1".to_string(),
        range: "A1:A5".to_string(),
        columns: vec![TableColumn {
            name: "Col".to_string(),
            totals_row_function: None,
            totals_row_label: None,
        }],
        ..TableConfig::default()
    };
    wb.add_table("Sheet1", &config).unwrap();
    let result = wb.add_table("Sheet1", &config);
    assert!(matches!(
        result.unwrap_err(),
        Error::TableAlreadyExists { .. }
    ));
}

#[test]
fn test_add_table_invalid_config() {
    use crate::table::TableConfig;

    let mut wb = Workbook::new();
    let config = TableConfig {
        name: String::new(),
        range: "A1:B5".to_string(),
        ..TableConfig::default()
    };
    assert!(wb.add_table("Sheet1", &config).is_err());
}

#[test]
fn test_add_table_rejects_column_count_mismatch_without_mutation() {
    use crate::table::{TableColumn, TableConfig};

    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "existing").unwrap();
    let config = TableConfig {
        name: "Mismatch".to_string(),
        display_name: "Mismatch".to_string(),
        range: "A1:B2".to_string(),
        columns: vec![TableColumn {
            name: "Only column".to_string(),
            totals_row_function: None,
            totals_row_label: None,
        }],
        ..TableConfig::default()
    };

    let error = wb.add_table("Sheet1", &config).unwrap_err();

    assert!(matches!(error, Error::InvalidArgument(_)));
    assert_eq!(wb.get_tables("Sheet1").unwrap().len(), 0);
    assert_eq!(
        wb.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("existing".to_string())
    );
    assert_eq!(wb.get_cell_value("Sheet1", "B1").unwrap(), CellValue::Empty);
}

#[test]
fn test_add_table_writes_header_cells_and_roundtrips() {
    use crate::table::{TableColumn, TableConfig};

    let dir = TempDir::new().unwrap();
    let path = dir.path().join("table_headers.xlsx");
    let mut wb = Workbook::new();
    let config = TableConfig {
        name: "Sales".to_string(),
        display_name: "Sales".to_string(),
        range: "B3:C5".to_string(),
        columns: vec![
            TableColumn {
                name: "Product".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            },
            TableColumn {
                name: "Quantity".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            },
        ],
        ..TableConfig::default()
    };

    wb.add_table("Sheet1", &config).unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", "B3").unwrap(),
        CellValue::String("Product".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", "C3").unwrap(),
        CellValue::String("Quantity".to_string())
    );

    wb.save(&path).unwrap();
    let wb = Workbook::open(&path).unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", "B3").unwrap(),
        CellValue::String("Product".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", "C3").unwrap(),
        CellValue::String("Quantity".to_string())
    );
}

#[test]
fn test_conditional_text_rules_roundtrip_with_priorities_and_formats() {
    use crate::conditional::{ConditionalFormatRule, ConditionalFormatType, ConditionalStyle};
    use crate::style::NumFmtStyle;

    let dir = TempDir::new().unwrap();
    let path = dir.path().join("conditional_text_rules.xlsx");
    let mut wb = Workbook::new();
    let rules = ["0.0%", "#,##0"].map(|format_code| ConditionalFormatRule {
        rule_type: ConditionalFormatType::ContainsText {
            text: "review".to_string(),
        },
        format: Some(ConditionalStyle {
            num_fmt: Some(NumFmtStyle::Custom(format_code.to_string())),
            ..ConditionalStyle::default()
        }),
        priority: None,
        stop_if_true: false,
    });

    wb.set_conditional_format("Sheet1", "B2:B10", &rules)
        .unwrap();
    wb.save(&path).unwrap();

    let wb = Workbook::open(&path).unwrap();
    let formats = wb.get_conditional_formats("Sheet1").unwrap();
    assert_eq!(formats.len(), 1);
    assert_eq!(formats[0].0, "B2:B10");
    assert_eq!(formats[0].1.len(), 2);
    assert_eq!(formats[0].1[0].priority, Some(1));
    assert_eq!(formats[0].1[1].priority, Some(2));
    for rule in &formats[0].1 {
        assert!(matches!(
            rule.rule_type,
            ConditionalFormatType::ContainsText { ref text } if text == "review"
        ));
    }
    assert!(matches!(
        formats[0].1[0]
            .format
            .as_ref()
            .and_then(|style| style.num_fmt.as_ref()),
        Some(NumFmtStyle::Custom(code)) if code == "0.0%"
    ));
    assert!(matches!(
        formats[0].1[1]
            .format
            .as_ref()
            .and_then(|style| style.num_fmt.as_ref()),
        Some(NumFmtStyle::Custom(code)) if code == "#,##0"
    ));
}

#[test]
fn test_add_table_sheet_not_found() {
    use crate::table::{TableColumn, TableConfig};

    let mut wb = Workbook::new();
    let config = TableConfig {
        name: "TestTable1".to_string(),
        display_name: "TestTable1".to_string(),
        range: "A1:A5".to_string(),
        columns: vec![TableColumn {
            name: "Col".to_string(),
            totals_row_function: None,
            totals_row_label: None,
        }],
        ..TableConfig::default()
    };
    let result = wb.add_table("NoSheet", &config);
    assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
}

#[test]
fn test_get_tables_empty() {
    let wb = Workbook::new();
    let tables = wb.get_tables("Sheet1").unwrap();
    assert!(tables.is_empty());
}

#[test]
fn test_get_tables_sheet_not_found() {
    let wb = Workbook::new();
    let result = wb.get_tables("NoSheet");
    assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
}

#[test]
fn test_lazy_get_tables_without_mutation() {
    use crate::table::{TableColumn, TableConfig};

    let mut wb = Workbook::new();
    wb.add_table(
        "Sheet1",
        &TableConfig {
            name: "LazyTable".to_string(),
            display_name: "LazyTable".to_string(),
            range: "A1:B5".to_string(),
            columns: vec![
                TableColumn {
                    name: "A".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
                TableColumn {
                    name: "B".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
            ],
            ..TableConfig::default()
        },
    )
    .unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    let tables = wb2.get_tables("Sheet1").unwrap();
    assert_eq!(tables.len(), 1);
    assert_eq!(tables[0].name, "LazyTable");
}

#[test]
fn test_delete_table() {
    use crate::table::{TableColumn, TableConfig};

    let mut wb = Workbook::new();
    let config = TableConfig {
        name: "TestTable1".to_string(),
        display_name: "TestTable1".to_string(),
        range: "A1:A5".to_string(),
        columns: vec![TableColumn {
            name: "Col".to_string(),
            totals_row_function: None,
            totals_row_label: None,
        }],
        ..TableConfig::default()
    };
    wb.add_table("Sheet1", &config).unwrap();
    assert_eq!(wb.get_tables("Sheet1").unwrap().len(), 1);

    wb.delete_table("Sheet1", "TestTable1").unwrap();
    assert!(wb.get_tables("Sheet1").unwrap().is_empty());
}

#[test]
fn test_delete_table_not_found() {
    let mut wb = Workbook::new();
    let result = wb.delete_table("Sheet1", "NoTable");
    assert!(matches!(result.unwrap_err(), Error::TableNotFound { .. }));
}

#[test]
fn test_delete_table_wrong_sheet() {
    use crate::table::{TableColumn, TableConfig};

    let mut wb = Workbook::new();
    wb.new_sheet("Sheet2").unwrap();
    let config = TableConfig {
        name: "TestTable1".to_string(),
        display_name: "TestTable1".to_string(),
        range: "A1:A5".to_string(),
        columns: vec![TableColumn {
            name: "Col".to_string(),
            totals_row_function: None,
            totals_row_label: None,
        }],
        ..TableConfig::default()
    };
    wb.add_table("Sheet1", &config).unwrap();

    let result = wb.delete_table("Sheet2", "TestTable1");
    assert!(matches!(result.unwrap_err(), Error::TableNotFound { .. }));
    // Table should still exist on Sheet1.
    assert_eq!(wb.get_tables("Sheet1").unwrap().len(), 1);
}

#[test]
fn test_multiple_tables_on_sheet() {
    use crate::table::{TableColumn, TableConfig};

    let mut wb = Workbook::new();
    let config1 = TableConfig {
        name: "TestTable1".to_string(),
        display_name: "TestTable1".to_string(),
        range: "A1:B5".to_string(),
        columns: vec![
            TableColumn {
                name: "Name".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            },
            TableColumn {
                name: "Score".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            },
        ],
        ..TableConfig::default()
    };
    let config2 = TableConfig {
        name: "TestTable2".to_string(),
        display_name: "TestTable2".to_string(),
        range: "D1:E5".to_string(),
        columns: vec![
            TableColumn {
                name: "City".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            },
            TableColumn {
                name: "Population".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            },
        ],
        ..TableConfig::default()
    };
    wb.add_table("Sheet1", &config1).unwrap();
    wb.add_table("Sheet1", &config2).unwrap();

    let tables = wb.get_tables("Sheet1").unwrap();
    assert_eq!(tables.len(), 2);
    assert_eq!(tables[0].name, "TestTable1");
    assert_eq!(tables[1].name, "TestTable2");
}

#[test]
fn test_tables_on_different_sheets() {
    use crate::table::{TableColumn, TableConfig};

    let mut wb = Workbook::new();
    wb.new_sheet("Sheet2").unwrap();
    let config1 = TableConfig {
        name: "TestTable1".to_string(),
        display_name: "TestTable1".to_string(),
        range: "A1:A5".to_string(),
        columns: vec![TableColumn {
            name: "Col1".to_string(),
            totals_row_function: None,
            totals_row_label: None,
        }],
        ..TableConfig::default()
    };
    let config2 = TableConfig {
        name: "TestTable2".to_string(),
        display_name: "TestTable2".to_string(),
        range: "A1:A5".to_string(),
        columns: vec![TableColumn {
            name: "Col2".to_string(),
            totals_row_function: None,
            totals_row_label: None,
        }],
        ..TableConfig::default()
    };
    wb.add_table("Sheet1", &config1).unwrap();
    wb.add_table("Sheet2", &config2).unwrap();

    assert_eq!(wb.get_tables("Sheet1").unwrap().len(), 1);
    assert_eq!(wb.get_tables("Sheet2").unwrap().len(), 1);
    assert_eq!(wb.get_tables("Sheet1").unwrap()[0].name, "TestTable1");
    assert_eq!(wb.get_tables("Sheet2").unwrap()[0].name, "TestTable2");
}

#[test]
fn test_table_save_produces_zip_parts() {
    use crate::table::{TableColumn, TableConfig};

    let dir = TempDir::new().unwrap();
    let path = dir.path().join("table_parts.xlsx");

    let mut wb = Workbook::new();
    let config = TableConfig {
        name: "Sales".to_string(),
        display_name: "Sales".to_string(),
        range: "A1:C5".to_string(),
        columns: vec![
            TableColumn {
                name: "Product".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            },
            TableColumn {
                name: "Qty".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            },
            TableColumn {
                name: "Price".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            },
        ],
        style_name: Some("TableStyleMedium2".to_string()),
        ..TableConfig::default()
    };
    wb.add_table("Sheet1", &config).unwrap();
    wb.save(&path).unwrap();

    let file = std::fs::File::open(&path).unwrap();
    let mut archive = zip::ZipArchive::new(file).unwrap();

    assert!(
        archive.by_name("xl/tables/table1.xml").is_ok(),
        "table1.xml should be present in the ZIP"
    );
    assert!(
        archive
            .by_name("xl/worksheets/_rels/sheet1.xml.rels")
            .is_ok(),
        "worksheet rels should be present"
    );

    // Verify table XML content.
    let mut table_data = Vec::new();
    archive
        .by_name("xl/tables/table1.xml")
        .unwrap()
        .read_to_end(&mut table_data)
        .unwrap();
    let table_str = String::from_utf8(table_data).unwrap();
    assert!(table_str.contains("Sales"));
    assert!(table_str.contains("A1:C5"));
    assert!(table_str.contains("TableStyleMedium2"));
    assert!(table_str.contains("autoFilter"));
    assert!(table_str.contains("tableColumn"));

    // Verify worksheet XML has tableParts element.
    let mut ws_data = Vec::new();
    archive
        .by_name("xl/worksheets/sheet1.xml")
        .unwrap()
        .read_to_end(&mut ws_data)
        .unwrap();
    let ws_str = String::from_utf8(ws_data).unwrap();
    assert!(
        ws_str.contains("tableParts"),
        "worksheet should contain tableParts element"
    );
    assert!(
        ws_str.contains("tablePart"),
        "worksheet should contain tablePart reference"
    );

    // Verify content types include the table.
    let mut ct_data = Vec::new();
    archive
        .by_name("[Content_Types].xml")
        .unwrap()
        .read_to_end(&mut ct_data)
        .unwrap();
    let ct_str = String::from_utf8(ct_data).unwrap();
    assert!(
        ct_str.contains("table+xml"),
        "content types should reference the table"
    );

    // Verify worksheet rels include a table relationship.
    let mut rels_data = Vec::new();
    archive
        .by_name("xl/worksheets/_rels/sheet1.xml.rels")
        .unwrap()
        .read_to_end(&mut rels_data)
        .unwrap();
    let rels_str = String::from_utf8(rels_data).unwrap();
    assert!(
        rels_str.contains("relationships/table"),
        "worksheet rels should reference the table"
    );
}

#[test]
fn test_table_roundtrip_save_open() {
    use crate::table::{TableColumn, TableConfig};

    let dir = TempDir::new().unwrap();
    let path = dir.path().join("table_roundtrip.xlsx");

    let mut wb = Workbook::new();
    let config = TableConfig {
        name: "Inventory".to_string(),
        display_name: "Inventory".to_string(),
        range: "A1:D10".to_string(),
        columns: vec![
            TableColumn {
                name: "Item".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            },
            TableColumn {
                name: "Stock".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            },
            TableColumn {
                name: "Price".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            },
            TableColumn {
                name: "Supplier".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            },
        ],
        show_header_row: true,
        style_name: Some("TableStyleLight1".to_string()),
        auto_filter: true,
        ..TableConfig::default()
    };
    wb.add_table("Sheet1", &config).unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let tables = wb2.get_tables("Sheet1").unwrap();
    assert_eq!(tables.len(), 1);
    assert_eq!(tables[0].name, "Inventory");
    assert_eq!(tables[0].display_name, "Inventory");
    assert_eq!(tables[0].range, "A1:D10");
    assert_eq!(
        tables[0].columns,
        vec!["Item", "Stock", "Price", "Supplier"]
    );
    assert!(tables[0].auto_filter);
    assert!(tables[0].show_header_row);
    assert_eq!(tables[0].style_name, Some("TableStyleLight1".to_string()));
}

#[test]
fn test_table_roundtrip_multiple_tables() {
    use crate::table::{TableColumn, TableConfig};

    let dir = TempDir::new().unwrap();
    let path = dir.path().join("multi_table_roundtrip.xlsx");

    let mut wb = Workbook::new();
    wb.new_sheet("Sheet2").unwrap();
    wb.add_table(
        "Sheet1",
        &TableConfig {
            name: "TestTable1".to_string(),
            display_name: "TestTable1".to_string(),
            range: "A1:B5".to_string(),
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
    wb.add_table(
        "Sheet2",
        &TableConfig {
            name: "TestTable2".to_string(),
            display_name: "TestTable2".to_string(),
            range: "C1:D8".to_string(),
            columns: vec![
                TableColumn {
                    name: "Category".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
                TableColumn {
                    name: "Count".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
            ],
            auto_filter: false,
            ..TableConfig::default()
        },
    )
    .unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let t1 = wb2.get_tables("Sheet1").unwrap();
    assert_eq!(t1.len(), 1);
    assert_eq!(t1[0].name, "TestTable1");
    assert_eq!(t1[0].range, "A1:B5");

    let t2 = wb2.get_tables("Sheet2").unwrap();
    assert_eq!(t2.len(), 1);
    assert_eq!(t2[0].name, "TestTable2");
    assert_eq!(t2[0].range, "C1:D8");
    assert!(!t2[0].auto_filter);
}

#[test]
fn test_table_roundtrip_resave() {
    use crate::table::{TableColumn, TableConfig};

    let dir = TempDir::new().unwrap();
    let path1 = dir.path().join("table_resave1.xlsx");
    let path2 = dir.path().join("table_resave2.xlsx");

    let mut wb = Workbook::new();
    wb.add_table(
        "Sheet1",
        &TableConfig {
            name: "TestTable1".to_string(),
            display_name: "TestTable1".to_string(),
            range: "A1:B3".to_string(),
            columns: vec![
                TableColumn {
                    name: "X".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
                TableColumn {
                    name: "Y".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
            ],
            ..TableConfig::default()
        },
    )
    .unwrap();
    wb.save(&path1).unwrap();

    let wb2 = Workbook::open(&path1).unwrap();
    wb2.save(&path2).unwrap();

    let wb3 = Workbook::open(&path2).unwrap();
    let tables = wb3.get_tables("Sheet1").unwrap();
    assert_eq!(tables.len(), 1);
    assert_eq!(tables[0].name, "TestTable1");
    assert_eq!(tables[0].columns, vec!["X", "Y"]);
}

#[test]
fn test_delete_sheet_removes_tables() {
    use crate::table::{TableColumn, TableConfig};

    let mut wb = Workbook::new();
    wb.new_sheet("Sheet2").unwrap();
    wb.add_table(
        "Sheet1",
        &TableConfig {
            name: "TestTable1".to_string(),
            display_name: "TestTable1".to_string(),
            range: "A1:A5".to_string(),
            columns: vec![TableColumn {
                name: "Col".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            }],
            ..TableConfig::default()
        },
    )
    .unwrap();
    wb.add_table(
        "Sheet2",
        &TableConfig {
            name: "TestTable2".to_string(),
            display_name: "TestTable2".to_string(),
            range: "A1:A5".to_string(),
            columns: vec![TableColumn {
                name: "Col".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            }],
            ..TableConfig::default()
        },
    )
    .unwrap();

    wb.delete_sheet("Sheet1").unwrap();
    // T1 should be gone, T2 should still exist on Sheet2.
    let tables = wb.get_tables("Sheet2").unwrap();
    assert_eq!(tables.len(), 1);
    assert_eq!(tables[0].name, "TestTable2");
}

#[test]
fn test_table_with_no_auto_filter() {
    use crate::table::{TableColumn, TableConfig};

    let dir = TempDir::new().unwrap();
    let path = dir.path().join("table_no_filter.xlsx");

    let mut wb = Workbook::new();
    wb.add_table(
        "Sheet1",
        &TableConfig {
            name: "Plain".to_string(),
            display_name: "Plain".to_string(),
            range: "A1:B3".to_string(),
            columns: vec![
                TableColumn {
                    name: "A".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
                TableColumn {
                    name: "B".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
            ],
            auto_filter: false,
            ..TableConfig::default()
        },
    )
    .unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let tables = wb2.get_tables("Sheet1").unwrap();
    assert_eq!(tables.len(), 1);
    assert!(!tables[0].auto_filter);
}

#[test]
fn test_set_and_get_sheet_view_options_defaults() {
    let wb = Workbook::new();
    let opts = wb.get_sheet_view_options("Sheet1").unwrap();
    assert_eq!(opts.show_gridlines, Some(true));
    assert_eq!(opts.show_formulas, Some(false));
    assert_eq!(opts.show_row_col_headers, Some(true));
    assert_eq!(opts.zoom_scale, Some(100));
    assert_eq!(opts.view_mode, Some(crate::sheet::ViewMode::Normal));
    assert!(opts.top_left_cell.is_none());
}

#[test]
fn test_set_sheet_view_options_gridlines_off() {
    let mut wb = Workbook::new();
    wb.set_sheet_view_options(
        "Sheet1",
        &crate::sheet::SheetViewOptions {
            show_gridlines: Some(false),
            ..Default::default()
        },
    )
    .unwrap();

    let opts = wb.get_sheet_view_options("Sheet1").unwrap();
    assert_eq!(opts.show_gridlines, Some(false));
}

#[test]
fn test_set_sheet_view_options_zoom() {
    let mut wb = Workbook::new();
    wb.set_sheet_view_options(
        "Sheet1",
        &crate::sheet::SheetViewOptions {
            zoom_scale: Some(150),
            ..Default::default()
        },
    )
    .unwrap();

    let opts = wb.get_sheet_view_options("Sheet1").unwrap();
    assert_eq!(opts.zoom_scale, Some(150));
}

#[test]
fn test_set_sheet_view_options_zoom_invalid_low() {
    let mut wb = Workbook::new();
    let result = wb.set_sheet_view_options(
        "Sheet1",
        &crate::sheet::SheetViewOptions {
            zoom_scale: Some(5),
            ..Default::default()
        },
    );
    assert!(result.is_err());
}

#[test]
fn test_set_sheet_view_options_zoom_invalid_high() {
    let mut wb = Workbook::new();
    let result = wb.set_sheet_view_options(
        "Sheet1",
        &crate::sheet::SheetViewOptions {
            zoom_scale: Some(500),
            ..Default::default()
        },
    );
    assert!(result.is_err());
}

#[test]
fn test_set_sheet_view_options_view_mode() {
    let mut wb = Workbook::new();
    wb.set_sheet_view_options(
        "Sheet1",
        &crate::sheet::SheetViewOptions {
            view_mode: Some(crate::sheet::ViewMode::PageBreak),
            ..Default::default()
        },
    )
    .unwrap();

    let opts = wb.get_sheet_view_options("Sheet1").unwrap();
    assert_eq!(opts.view_mode, Some(crate::sheet::ViewMode::PageBreak));
}

#[test]
fn test_set_sheet_view_options_page_layout() {
    let mut wb = Workbook::new();
    wb.set_sheet_view_options(
        "Sheet1",
        &crate::sheet::SheetViewOptions {
            view_mode: Some(crate::sheet::ViewMode::PageLayout),
            ..Default::default()
        },
    )
    .unwrap();

    let opts = wb.get_sheet_view_options("Sheet1").unwrap();
    assert_eq!(opts.view_mode, Some(crate::sheet::ViewMode::PageLayout));
}

#[test]
fn test_set_sheet_view_options_show_formulas() {
    let mut wb = Workbook::new();
    wb.set_sheet_view_options(
        "Sheet1",
        &crate::sheet::SheetViewOptions {
            show_formulas: Some(true),
            ..Default::default()
        },
    )
    .unwrap();

    let opts = wb.get_sheet_view_options("Sheet1").unwrap();
    assert_eq!(opts.show_formulas, Some(true));
}

#[test]
fn test_set_sheet_view_options_top_left_cell() {
    let mut wb = Workbook::new();
    wb.set_sheet_view_options(
        "Sheet1",
        &crate::sheet::SheetViewOptions {
            top_left_cell: Some("C10".to_string()),
            ..Default::default()
        },
    )
    .unwrap();

    let opts = wb.get_sheet_view_options("Sheet1").unwrap();
    assert_eq!(opts.top_left_cell, Some("C10".to_string()));
}

#[test]
fn test_sheet_view_options_roundtrip() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("view_opts.xlsx");

    let mut wb = Workbook::new();
    wb.set_sheet_view_options(
        "Sheet1",
        &crate::sheet::SheetViewOptions {
            show_gridlines: Some(false),
            show_formulas: Some(true),
            zoom_scale: Some(200),
            view_mode: Some(crate::sheet::ViewMode::PageBreak),
            top_left_cell: Some("B5".to_string()),
            ..Default::default()
        },
    )
    .unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let opts = wb2.get_sheet_view_options("Sheet1").unwrap();
    assert_eq!(opts.show_gridlines, Some(false));
    assert_eq!(opts.show_formulas, Some(true));
    assert_eq!(opts.zoom_scale, Some(200));
    assert_eq!(opts.view_mode, Some(crate::sheet::ViewMode::PageBreak));
    assert_eq!(opts.top_left_cell, Some("B5".to_string()));
}

#[test]
fn test_sheet_view_options_nonexistent_sheet() {
    let wb = Workbook::new();
    let result = wb.get_sheet_view_options("NoSheet");
    assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
}

#[test]
fn test_set_sheet_view_options_preserves_panes() {
    let mut wb = Workbook::new();
    wb.set_panes("Sheet1", "B2").unwrap();
    wb.set_sheet_view_options(
        "Sheet1",
        &crate::sheet::SheetViewOptions {
            zoom_scale: Some(150),
            ..Default::default()
        },
    )
    .unwrap();

    assert_eq!(wb.get_panes("Sheet1").unwrap(), Some("B2".to_string()));
    let opts = wb.get_sheet_view_options("Sheet1").unwrap();
    assert_eq!(opts.zoom_scale, Some(150));
}

#[test]
fn test_get_sheet_visibility_default() {
    let wb = Workbook::new();
    let vis = wb.get_sheet_visibility("Sheet1").unwrap();
    assert_eq!(vis, crate::sheet::SheetVisibility::Visible);
}

#[test]
fn test_set_sheet_visibility_hidden() {
    let mut wb = Workbook::new();
    wb.new_sheet("Sheet2").unwrap();
    wb.set_sheet_visibility("Sheet1", crate::sheet::SheetVisibility::Hidden)
        .unwrap();

    let vis = wb.get_sheet_visibility("Sheet1").unwrap();
    assert_eq!(vis, crate::sheet::SheetVisibility::Hidden);
    let vis2 = wb.get_sheet_visibility("Sheet2").unwrap();
    assert_eq!(vis2, crate::sheet::SheetVisibility::Visible);
}

#[test]
fn test_set_sheet_visibility_very_hidden() {
    let mut wb = Workbook::new();
    wb.new_sheet("Sheet2").unwrap();
    wb.set_sheet_visibility("Sheet1", crate::sheet::SheetVisibility::VeryHidden)
        .unwrap();

    let vis = wb.get_sheet_visibility("Sheet1").unwrap();
    assert_eq!(vis, crate::sheet::SheetVisibility::VeryHidden);
}

#[test]
fn test_set_sheet_visibility_back_to_visible() {
    let mut wb = Workbook::new();
    wb.new_sheet("Sheet2").unwrap();
    wb.set_sheet_visibility("Sheet1", crate::sheet::SheetVisibility::Hidden)
        .unwrap();
    wb.set_sheet_visibility("Sheet1", crate::sheet::SheetVisibility::Visible)
        .unwrap();

    let vis = wb.get_sheet_visibility("Sheet1").unwrap();
    assert_eq!(vis, crate::sheet::SheetVisibility::Visible);
}

#[test]
fn test_set_sheet_visibility_cannot_hide_last_visible() {
    let mut wb = Workbook::new();
    let result = wb.set_sheet_visibility("Sheet1", crate::sheet::SheetVisibility::Hidden);
    assert!(result.is_err());
    assert!(result.unwrap_err().to_string().contains("last visible"));
}

#[test]
fn test_set_sheet_visibility_cannot_hide_all() {
    let mut wb = Workbook::new();
    wb.new_sheet("Sheet2").unwrap();
    wb.set_sheet_visibility("Sheet1", crate::sheet::SheetVisibility::Hidden)
        .unwrap();

    let result = wb.set_sheet_visibility("Sheet2", crate::sheet::SheetVisibility::Hidden);
    assert!(result.is_err());
}

#[test]
fn test_sheet_visibility_nonexistent_sheet() {
    let wb = Workbook::new();
    let result = wb.get_sheet_visibility("NoSheet");
    assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
}

#[test]
fn test_sheet_visibility_roundtrip() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("visibility.xlsx");

    let mut wb = Workbook::new();
    wb.new_sheet("Sheet2").unwrap();
    wb.new_sheet("Sheet3").unwrap();
    wb.set_sheet_visibility("Sheet2", crate::sheet::SheetVisibility::Hidden)
        .unwrap();
    wb.set_sheet_visibility("Sheet3", crate::sheet::SheetVisibility::VeryHidden)
        .unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    assert_eq!(
        wb2.get_sheet_visibility("Sheet1").unwrap(),
        crate::sheet::SheetVisibility::Visible
    );
    assert_eq!(
        wb2.get_sheet_visibility("Sheet2").unwrap(),
        crate::sheet::SheetVisibility::Hidden
    );
    assert_eq!(
        wb2.get_sheet_visibility("Sheet3").unwrap(),
        crate::sheet::SheetVisibility::VeryHidden
    );
}

#[test]
fn test_sheet_view_options_show_row_col_headers_off() {
    let mut wb = Workbook::new();
    wb.set_sheet_view_options(
        "Sheet1",
        &crate::sheet::SheetViewOptions {
            show_row_col_headers: Some(false),
            ..Default::default()
        },
    )
    .unwrap();

    let opts = wb.get_sheet_view_options("Sheet1").unwrap();
    assert_eq!(opts.show_row_col_headers, Some(false));
}

#[test]
fn test_table_path_no_collision_after_delete() {
    use crate::table::{TableColumn, TableConfig};

    let dir = TempDir::new().unwrap();
    let path = dir.path().join("table_path_collision.xlsx");

    let mut wb = Workbook::new();
    let make_config = |name: &str, range: &str| TableConfig {
        name: name.to_string(),
        display_name: name.to_string(),
        range: range.to_string(),
        columns: vec![
            TableColumn {
                name: "A".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            },
            TableColumn {
                name: "B".to_string(),
                totals_row_function: None,
                totals_row_label: None,
            },
        ],
        ..TableConfig::default()
    };

    wb.add_table("Sheet1", &make_config("TestTable1", "A1:B5"))
        .unwrap();
    wb.add_table("Sheet1", &make_config("TestTable2", "D1:E5"))
        .unwrap();
    wb.delete_table("Sheet1", "TestTable1").unwrap();
    wb.add_table("Sheet1", &make_config("TestTable3", "G1:H5"))
        .unwrap();

    let paths: Vec<&str> = wb.tables.iter().map(|(p, _, _)| p.as_str()).collect();
    let mut unique_paths = paths.clone();
    unique_paths.sort();
    unique_paths.dedup();
    assert_eq!(
        paths.len(),
        unique_paths.len(),
        "table paths must be unique: {:?}",
        paths
    );

    wb.save(&path).unwrap();
    let wb2 = Workbook::open(&path).unwrap();
    let tables = wb2.get_tables("Sheet1").unwrap();
    assert_eq!(tables.len(), 2);
    let names: Vec<&str> = tables.iter().map(|t| t.name.as_str()).collect();
    assert!(names.contains(&"TestTable2"));
    assert!(names.contains(&"TestTable3"));
}

#[test]
fn test_dangling_table_parts_after_reopen_delete_save() {
    use crate::table::{TableColumn, TableConfig};

    let dir = TempDir::new().unwrap();
    let path1 = dir.path().join("dangling_tp_step1.xlsx");
    let path2 = dir.path().join("dangling_tp_step2.xlsx");

    let mut wb = Workbook::new();
    wb.add_table(
        "Sheet1",
        &TableConfig {
            name: "TestTable1".to_string(),
            display_name: "TestTable1".to_string(),
            range: "A1:B5".to_string(),
            columns: vec![
                TableColumn {
                    name: "X".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
                TableColumn {
                    name: "Y".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
            ],
            ..TableConfig::default()
        },
    )
    .unwrap();
    wb.save(&path1).unwrap();

    let mut wb2 = Workbook::open(&path1).unwrap();
    assert_eq!(wb2.get_tables("Sheet1").unwrap().len(), 1);
    wb2.delete_table("Sheet1", "TestTable1").unwrap();
    wb2.save(&path2).unwrap();

    let file = std::fs::File::open(&path2).unwrap();
    let mut archive = zip::ZipArchive::new(file).unwrap();
    let mut ws_data = Vec::new();
    archive
        .by_name("xl/worksheets/sheet1.xml")
        .unwrap()
        .read_to_end(&mut ws_data)
        .unwrap();
    let ws_str = String::from_utf8(ws_data).unwrap();
    assert!(
        !ws_str.contains("tableParts"),
        "worksheet XML must not contain tableParts after all tables are deleted"
    );

    assert!(
        archive.by_name("xl/tables/table1.xml").is_err(),
        "table1.xml must not be present after deletion"
    );

    let wb3 = Workbook::open(&path2).unwrap();
    assert!(wb3.get_tables("Sheet1").unwrap().is_empty());
}

#[test]
fn test_workbook_add_threaded_comment() {
    let mut wb = Workbook::new();
    let input = crate::threaded_comment::ThreadedCommentInput {
        author: "Alice".to_string(),
        text: "Hello thread".to_string(),
        parent_id: None,
    };
    let id = wb.add_threaded_comment("Sheet1", "A1", &input).unwrap();
    assert!(!id.is_empty());

    let comments = wb.get_threaded_comments("Sheet1").unwrap();
    assert_eq!(comments.len(), 1);
    assert_eq!(comments[0].cell_ref, "A1");
    assert_eq!(comments[0].text, "Hello thread");
    assert_eq!(comments[0].author, "Alice");
}

#[test]
fn test_workbook_threaded_comment_reply() {
    let mut wb = Workbook::new();
    let parent_id = wb
        .add_threaded_comment(
            "Sheet1",
            "A1",
            &crate::threaded_comment::ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "Initial".to_string(),
                parent_id: None,
            },
        )
        .unwrap();

    wb.add_threaded_comment(
        "Sheet1",
        "A1",
        &crate::threaded_comment::ThreadedCommentInput {
            author: "Bob".to_string(),
            text: "Reply".to_string(),
            parent_id: Some(parent_id.clone()),
        },
    )
    .unwrap();

    let comments = wb.get_threaded_comments("Sheet1").unwrap();
    assert_eq!(comments.len(), 2);
    assert_eq!(comments[1].parent_id, Some(parent_id));
}

#[test]
fn test_workbook_threaded_comments_by_cell() {
    let mut wb = Workbook::new();
    wb.add_threaded_comment(
        "Sheet1",
        "A1",
        &crate::threaded_comment::ThreadedCommentInput {
            author: "Alice".to_string(),
            text: "On A1".to_string(),
            parent_id: None,
        },
    )
    .unwrap();
    wb.add_threaded_comment(
        "Sheet1",
        "B2",
        &crate::threaded_comment::ThreadedCommentInput {
            author: "Bob".to_string(),
            text: "On B2".to_string(),
            parent_id: None,
        },
    )
    .unwrap();

    let a1 = wb.get_threaded_comments_by_cell("Sheet1", "A1").unwrap();
    assert_eq!(a1.len(), 1);
    assert_eq!(a1[0].text, "On A1");

    let b2 = wb.get_threaded_comments_by_cell("Sheet1", "B2").unwrap();
    assert_eq!(b2.len(), 1);
    assert_eq!(b2[0].text, "On B2");
}

#[test]
fn test_workbook_delete_threaded_comment() {
    let mut wb = Workbook::new();
    let id = wb
        .add_threaded_comment(
            "Sheet1",
            "A1",
            &crate::threaded_comment::ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "Delete me".to_string(),
                parent_id: None,
            },
        )
        .unwrap();

    wb.delete_threaded_comment("Sheet1", &id).unwrap();
    let comments = wb.get_threaded_comments("Sheet1").unwrap();
    assert!(comments.is_empty());
}

#[test]
fn test_workbook_resolve_threaded_comment() {
    let mut wb = Workbook::new();
    let id = wb
        .add_threaded_comment(
            "Sheet1",
            "A1",
            &crate::threaded_comment::ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "Resolve me".to_string(),
                parent_id: None,
            },
        )
        .unwrap();

    wb.resolve_threaded_comment("Sheet1", &id, true).unwrap();
    let comments = wb.get_threaded_comments("Sheet1").unwrap();
    assert!(comments[0].done);

    wb.resolve_threaded_comment("Sheet1", &id, false).unwrap();
    let comments = wb.get_threaded_comments("Sheet1").unwrap();
    assert!(!comments[0].done);
}

#[test]
fn test_workbook_add_person() {
    let mut wb = Workbook::new();
    let id = wb.add_person(&crate::threaded_comment::PersonInput {
        display_name: "Alice".to_string(),
        user_id: Some("alice@example.com".to_string()),
        provider_id: Some("ADAL".to_string()),
    });
    assert!(!id.is_empty());

    let persons = wb.get_persons();
    assert_eq!(persons.len(), 1);
    assert_eq!(persons[0].display_name, "Alice");
}

#[test]
fn test_workbook_threaded_comment_roundtrip() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("threaded_comment_roundtrip.xlsx");

    let mut wb = Workbook::new();
    let id = wb
        .add_threaded_comment(
            "Sheet1",
            "A1",
            &crate::threaded_comment::ThreadedCommentInput {
                author: "Alice".to_string(),
                text: "Persisted comment".to_string(),
                parent_id: None,
            },
        )
        .unwrap();
    wb.resolve_threaded_comment("Sheet1", &id, true).unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let comments = wb2.get_threaded_comments("Sheet1").unwrap();
    assert_eq!(comments.len(), 1);
    assert_eq!(comments[0].cell_ref, "A1");
    assert_eq!(comments[0].text, "Persisted comment");
    assert_eq!(comments[0].author, "Alice");
    assert!(comments[0].done);

    let persons = wb2.get_persons();
    assert_eq!(persons.len(), 1);
    assert_eq!(persons[0].display_name, "Alice");
}

#[test]
fn test_workbook_threaded_comment_buffer_roundtrip() {
    let mut wb = Workbook::new();
    let parent_id = wb
        .add_threaded_comment(
            "Sheet1",
            "B2",
            &crate::threaded_comment::ThreadedCommentInput {
                author: "Bob".to_string(),
                text: "Buffer test".to_string(),
                parent_id: None,
            },
        )
        .unwrap();
    wb.add_threaded_comment(
        "Sheet1",
        "B2",
        &crate::threaded_comment::ThreadedCommentInput {
            author: "Alice".to_string(),
            text: "Buffer reply".to_string(),
            parent_id: Some(parent_id.clone()),
        },
    )
    .unwrap();

    let buf = wb.save_to_buffer().unwrap();
    let wb2 = Workbook::open_from_buffer(&buf).unwrap();

    let comments = wb2.get_threaded_comments("Sheet1").unwrap();
    assert_eq!(comments.len(), 2);
    assert_eq!(comments[0].text, "Buffer test");
    assert_eq!(comments[1].text, "Buffer reply");
    assert_eq!(comments[1].parent_id, Some(parent_id));
}

#[test]
fn test_workbook_threaded_comment_multiple_sheets() {
    let dir = TempDir::new().unwrap();
    let path = dir.path().join("tc_multi_sheet.xlsx");

    let mut wb = Workbook::new();
    wb.new_sheet("Sheet2").unwrap();

    wb.add_threaded_comment(
        "Sheet1",
        "A1",
        &crate::threaded_comment::ThreadedCommentInput {
            author: "Alice".to_string(),
            text: "Sheet1 comment".to_string(),
            parent_id: None,
        },
    )
    .unwrap();
    wb.add_threaded_comment(
        "Sheet2",
        "C3",
        &crate::threaded_comment::ThreadedCommentInput {
            author: "Bob".to_string(),
            text: "Sheet2 comment".to_string(),
            parent_id: None,
        },
    )
    .unwrap();
    wb.save(&path).unwrap();

    let wb2 = Workbook::open(&path).unwrap();
    let s1 = wb2.get_threaded_comments("Sheet1").unwrap();
    assert_eq!(s1.len(), 1);
    assert_eq!(s1[0].text, "Sheet1 comment");

    let s2 = wb2.get_threaded_comments("Sheet2").unwrap();
    assert_eq!(s2.len(), 1);
    assert_eq!(s2[0].text, "Sheet2 comment");

    let persons = wb2.get_persons();
    assert_eq!(persons.len(), 2);
}

#[test]
fn test_lazy_get_threaded_comments_without_mutation() {
    let mut wb = Workbook::new();
    wb.add_threaded_comment(
        "Sheet1",
        "A1",
        &crate::threaded_comment::ThreadedCommentInput {
            author: "Alice".to_string(),
            text: "Deferred threaded".to_string(),
            parent_id: None,
        },
    )
    .unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    let comments = wb2.get_threaded_comments("Sheet1").unwrap();
    assert_eq!(comments.len(), 1);
    assert_eq!(comments[0].cell_ref, "A1");
    assert_eq!(comments[0].text, "Deferred threaded");
    assert_eq!(comments[0].author, "Alice");

    let by_cell = wb2.get_threaded_comments_by_cell("Sheet1", "A1").unwrap();
    assert_eq!(by_cell.len(), 1);
    assert_eq!(by_cell[0].text, "Deferred threaded");
}

#[test]
fn test_lazy_get_persons_without_mutation() {
    let mut wb = Workbook::new();
    wb.add_threaded_comment(
        "Sheet1",
        "A1",
        &crate::threaded_comment::ThreadedCommentInput {
            author: "Alice".to_string(),
            text: "Deferred threaded".to_string(),
            parent_id: None,
        },
    )
    .unwrap();
    let buf = wb.save_to_buffer().unwrap();

    let opts = OpenOptions::new().read_mode(ReadMode::Lazy);
    let wb2 = Workbook::open_from_buffer_with_options(&buf, &opts).unwrap();
    let persons = wb2.get_persons();
    assert_eq!(persons.len(), 1);
    assert_eq!(persons[0].display_name, "Alice");
}

#[test]
fn test_workbook_threaded_comment_sheet_not_found() {
    let wb = Workbook::new();
    let result = wb.get_threaded_comments("NoSheet");
    assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
}

#[test]
fn defined_name_cannot_take_a_table_name_in_any_scope_or_case() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "h1").unwrap();
    wb.set_cell_value("Sheet1", "B1", "h2").unwrap();
    wb.add_table(
        "Sheet1",
        &crate::table::TableConfig {
            name: "Table1".to_string(),
            display_name: "Table1".to_string(),
            range: "A1:B3".to_string(),
            columns: vec![
                crate::table::TableColumn {
                    name: "h1".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
                crate::table::TableColumn {
                    name: "h2".to_string(),
                    totals_row_function: None,
                    totals_row_label: None,
                },
            ],
            ..crate::table::TableConfig::default()
        },
    )
    .unwrap();

    for (name, scope) in [("TABLE1", None), ("table1", Some("Sheet1"))] {
        let error = wb
            .set_defined_name(name, "Sheet1!$A$1", scope, None)
            .unwrap_err();
        assert!(matches!(error, Error::InvalidDefinedName(_)), "{name}");
    }

    // Tables still deferred after a reopen are found without hydration.
    let mut reopened = Workbook::open_from_buffer(&wb.save_to_buffer().unwrap()).unwrap();
    let error = reopened
        .set_defined_name("Table1", "Sheet1!$A$1", None, None)
        .unwrap_err();
    assert!(matches!(error, Error::InvalidDefinedName(_)));
    reopened
        .set_defined_name("Totals", "Sheet1!$A$1", None, None)
        .unwrap();
    assert!(reopened.get_all_defined_names().len() == 1);
}

#[test]
fn workbook_with_empty_defined_name_value_opens() {
    use std::io::Write;
    use zip::write::SimpleFileOptions;

    let mut wb = Workbook::new();
    wb.set_defined_name("Nm", "Sheet1!$A$1", None, None)
        .unwrap();
    assert!(matches!(
        wb.set_defined_name("Nm", " ", None, None).unwrap_err(),
        Error::InvalidDefinedName(_)
    ));
    let buffer = wb.save_to_buffer().unwrap();
    let workbook_xml = String::from_utf8(zip_part(&buffer, "xl/workbook.xml")).unwrap();
    let patched = workbook_xml.replace(
        "<definedName name=\"Nm\">Sheet1!$A$1</definedName>",
        "<definedName name=\"Nm\"/>",
    );
    assert_ne!(patched, workbook_xml);

    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(&buffer)).unwrap();
    let mut output = Vec::new();
    {
        let mut writer = zip::ZipWriter::new(std::io::Cursor::new(&mut output));
        let options =
            SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
        for index in 0..archive.len() {
            let mut entry = archive.by_index(index).unwrap();
            let name = entry.name().to_string();
            let mut bytes = Vec::new();
            entry.read_to_end(&mut bytes).unwrap();
            if name == "xl/workbook.xml" {
                bytes = patched.clone().into_bytes();
            }
            writer.start_file(name, options).unwrap();
            writer.write_all(&bytes).unwrap();
        }
        writer.finish().unwrap();
    }

    let reopened = Workbook::open_from_buffer(&output).unwrap();
    let names = reopened.get_all_defined_names();
    assert_eq!(names.len(), 1);
    assert_eq!(names[0].name, "Nm");
    assert_eq!(names[0].value, "");
    reopened.save_to_buffer().unwrap();
}

fn note(cell: String) -> crate::comment::CommentConfig {
    crate::comment::CommentConfig {
        cell,
        author: "Ann".to_string(),
        text: "Check".to_string(),
    }
}

/// `workbook` saved and opened in every mode that defers the drawing or not.
fn reopened_in_all_modes(workbook: &Workbook) -> Vec<Workbook> {
    let bytes = workbook.save_to_buffer().unwrap();
    let modes = [ReadMode::Lazy, ReadMode::Eager, ReadMode::Stream];
    let options = modes.into_iter().flat_map(|mode| {
        [
            crate::workbook::AuxParts::Deferred,
            crate::workbook::AuxParts::EagerLoad,
        ]
        .map(|parts| OpenOptions::new().read_mode(mode).aux_parts(parts))
    });
    options
        .map(|options| Workbook::open_from_buffer_with_options(&bytes, &options).unwrap())
        .collect()
}

/// How many bytes of VML `edit` scans.
fn scanned_bytes(edit: impl FnOnce()) -> usize {
    let bytes = || crate::vml::SCANNED_BYTES.with(std::cell::Cell::get);
    let before = bytes();
    edit();
    bytes() - before
}

#[test]
fn edits_of_notes_and_threads_read_the_stored_drawing_once() {
    let mut workbook = Workbook::new();
    for row in 1..=20 {
        workbook
            .add_comment("Sheet1", &note(format!("A{row}")))
            .unwrap();
    }
    let thread = crate::threaded_comment::ThreadedCommentInput {
        author: "Ann".to_string(),
        text: "Topic".to_string(),
        parent_id: None,
    };
    for mut workbook in reopened_in_all_modes(&workbook) {
        workbook.hydrate_comments(0).unwrap();
        let drawing = workbook.sheet_vml[0].as_ref().unwrap().len();
        let scanned = scanned_bytes(|| {
            for row in 1..=10 {
                workbook
                    .add_comment("Sheet1", &note(format!("B{row}")))
                    .unwrap();
                workbook
                    .remove_comment("Sheet1", &format!("A{row}"))
                    .unwrap();
                let id = workbook
                    .add_threaded_comment("Sheet1", &format!("C{row}"), &thread)
                    .unwrap();
                workbook.delete_threaded_comment("Sheet1", &id).unwrap();
                assert!(workbook.get_form_controls("Sheet1").unwrap().is_empty());
            }
        });
        // Listing no controls scans nothing else.
        assert_eq!(scanned, drawing);

        // A control that comes later is found, and so is one of a sheet that takes
        // the name of a deleted part.
        let button = crate::control::FormControlConfig::button("E5", "Run");
        workbook.add_form_control("Sheet1", button.clone()).unwrap();
        assert_eq!(workbook.get_form_controls("Sheet1").unwrap().len(), 1);
        workbook.copy_sheet("Sheet1", "Copy").unwrap();
        workbook.delete_sheet("Sheet1").unwrap();
        workbook.copy_sheet("Copy", "Copy 2").unwrap();
        for sheet in ["Copy", "Copy 2"] {
            let controls = workbook.get_form_controls(sheet).unwrap();
            assert_eq!(controls.len(), 1, "{sheet}");
            assert_eq!(workbook.get_comments(sheet).unwrap().len(), 20, "{sheet}");
        }
        let bytes = workbook.save_to_buffer().unwrap();
        let mut saved = Workbook::open_from_buffer(&bytes).unwrap();
        assert_eq!(saved.get_form_controls("Copy 2").unwrap().len(), 1);
    }
}

#[test]
fn deleting_a_stored_control_scans_the_drawing_once() {
    let mut workbook = Workbook::new();
    for row in 1..=10 {
        let button = crate::control::FormControlConfig::button(&format!("B{row}"), "Run");
        workbook.add_form_control("Sheet1", button).unwrap();
    }
    for mut workbook in reopened_in_all_modes(&workbook) {
        workbook.hydrate_comments(0).unwrap();
        let drawing = workbook.sheet_vml[0].as_ref().unwrap().len();
        let scanned = scanned_bytes(|| {
            for _ in 0..4 {
                workbook.delete_form_control("Sheet1", 1).unwrap();
            }
        });
        assert!(scanned <= 5 * drawing, "{scanned} of {drawing}");
        let controls = workbook.get_form_controls("Sheet1").unwrap();
        let cells: Vec<&str> = controls
            .iter()
            .map(|control| control.cell.as_str())
            .collect();
        assert_eq!(cells, ["B1", "B6", "B7", "B8", "B9", "B10"]);
    }
}

/// On a sheet whose only VML drawing belongs to the header, notes have to look
/// into the sheet for the drawing of their own.
#[test]
fn notes_look_for_their_drawing_once() {
    let mut workbook = Workbook::new();
    workbook.set_cell_value("Sheet1", "A1", 1.0).unwrap();
    let bytes = workbook.save_to_buffer().unwrap();
    let mut workbook = Workbook::open_from_buffer(&bytes).unwrap();
    let header = "xl/drawings/vmlDrawing1.vml";
    assert!(workbook
        .deferred_parts
        .insert(header.to_string(), b"<xml/>".to_vec()));
    let relationship = Relationship {
        id: "rId1".to_string(),
        rel_type: rel_types::VML_DRAWING.to_string(),
        target: "../drawings/vmlDrawing1.vml".to_string(),
        target_mode: None,
    };
    let relationships = workbook
        .worksheet_rels
        .entry(0)
        .or_insert_with(crate::workbook_paths::default_relationships);
    relationships.relationships.push(relationship);

    let spooled = || crate::workbook::SPOOLED_SHEETS.with(std::cell::Cell::get);
    let before = spooled();
    for row in 1..=10 {
        workbook
            .add_comment("Sheet1", &note(format!("B{row}")))
            .unwrap();
    }
    assert_eq!(spooled() - before, 1);
    assert!(workbook.sheet_vml[0].is_none());
}
