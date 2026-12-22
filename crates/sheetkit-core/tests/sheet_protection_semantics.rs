//! Sheet protection permissions as written to the package.
//!
//! OOXML `sheetProtection` permission attributes mean "this action is locked",
//! while `SheetProtectionConfig` fields mean "this action is allowed".

use std::collections::BTreeMap;
use std::io::{Cursor, Read};

use quick_xml::events::Event;
use sheetkit_core::sheet::SheetProtectionConfig;
use sheetkit_core::workbook::Workbook;

/// Attributes of `sheetProtection` in the first worksheet, booleans normalized
/// to `true`/`false` from any `xsd:boolean` lexical form.
fn protection_attributes(package: &[u8]) -> BTreeMap<String, bool> {
    let mut archive = zip::ZipArchive::new(Cursor::new(package)).unwrap();
    let mut xml = String::new();
    archive
        .by_name("xl/worksheets/sheet1.xml")
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();

    let mut reader = quick_xml::Reader::from_str(&xml);
    loop {
        match reader.read_event().unwrap() {
            Event::Start(element) | Event::Empty(element)
                if element.local_name().as_ref() == "sheetProtection" =>
            {
                return element
                    .attributes()
                    .map(|attribute| {
                        let attribute = attribute.unwrap();
                        let name = attribute.key.as_ref().to_string();
                        let value = match attribute.value.as_ref() {
                            "1" | "true" => true,
                            "0" | "false" => false,
                            other => panic!("{name} is not a boolean: {other}"),
                        };
                        (name, value)
                    })
                    .collect();
            }
            Event::Eof => panic!("no sheetProtection element in {xml}"),
            _ => {}
        }
    }
}

fn protected_package(config: &SheetProtectionConfig) -> Vec<u8> {
    let mut workbook = Workbook::new();
    workbook.protect_sheet("Sheet1", config).unwrap();
    workbook.save_to_buffer().unwrap()
}

fn attributes(expected: &[(&str, bool)]) -> BTreeMap<String, bool> {
    [("sheet", true), ("objects", true), ("scenarios", true)]
        .iter()
        .chain(expected)
        .map(|&(name, value)| (name.to_string(), value))
        .collect()
}

/// Permissions that are locked unless the schema attribute says otherwise.
const LOCKED_BY_DEFAULT: [&str; 11] = [
    "formatCells",
    "formatColumns",
    "formatRows",
    "insertColumns",
    "insertRows",
    "insertHyperlinks",
    "deleteColumns",
    "deleteRows",
    "sort",
    "autoFilter",
    "pivotTables",
];

#[test]
fn default_config_allows_selection_and_writes_no_permission_attribute() {
    let config = SheetProtectionConfig::default();
    assert!(config.select_locked_cells);
    assert!(config.select_unlocked_cells);
    assert_eq!(
        protection_attributes(&protected_package(&config)),
        attributes(&[])
    );
}

#[test]
fn allowed_actions_are_written_as_unlocked() {
    let package = protected_package(&SheetProtectionConfig {
        format_cells: true,
        sort: true,
        ..SheetProtectionConfig::default()
    });
    assert_eq!(
        protection_attributes(&package),
        attributes(&[("formatCells", false), ("sort", false)])
    );
}

#[test]
fn forbidden_selection_is_written_as_locked() {
    let package = protected_package(&SheetProtectionConfig {
        select_locked_cells: false,
        ..SheetProtectionConfig::default()
    });
    assert_eq!(
        protection_attributes(&package),
        attributes(&[("selectLockedCells", true)])
    );

    let package = protected_package(&SheetProtectionConfig {
        select_unlocked_cells: false,
        ..SheetProtectionConfig::default()
    });
    assert_eq!(
        protection_attributes(&package),
        attributes(&[("selectUnlockedCells", true)])
    );
}

#[test]
fn every_permission_allowed_unlocks_each_action() {
    let package = protected_package(&SheetProtectionConfig {
        password: None,
        select_locked_cells: true,
        select_unlocked_cells: true,
        format_cells: true,
        format_columns: true,
        format_rows: true,
        insert_columns: true,
        insert_rows: true,
        insert_hyperlinks: true,
        delete_columns: true,
        delete_rows: true,
        sort: true,
        auto_filter: true,
        pivot_tables: true,
    });
    let unlocked = LOCKED_BY_DEFAULT.map(|name| (name, false));
    assert_eq!(protection_attributes(&package), attributes(&unlocked));
}

#[test]
fn permissions_survive_save_and_reopen() {
    let package = protected_package(&SheetProtectionConfig {
        select_locked_cells: false,
        insert_rows: true,
        auto_filter: true,
        ..SheetProtectionConfig::default()
    });
    let mut reopened = Workbook::open_from_buffer(&package).unwrap();
    assert!(reopened.is_sheet_protected("Sheet1").unwrap());
    reopened.set_cell_value("Sheet1", "A1", "edited").unwrap();
    let saved = reopened.save_to_buffer().unwrap();
    assert_eq!(
        protection_attributes(&saved),
        attributes(&[
            ("selectLockedCells", true),
            ("insertRows", false),
            ("autoFilter", false),
        ])
    );
}
