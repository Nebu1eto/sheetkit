//! Helpers shared by the integration tests; use them with `mod support;`.

use std::collections::BTreeMap;

use sheetkit_core::workbook::Workbook;

pub mod excel;
pub mod heavy;
pub mod package;
pub mod rich_fixture;
pub mod xml_inventory;
pub mod xml_tree;

type Parts = BTreeMap<String, Vec<u8>>;
type Edit = fn(&str) -> String;
type Replacement<'a> = (&'a str, String);

// Every test binary compiles this module but calls only some of its helpers.
// These constants fix the signatures that the tests rely on, and they keep the
// helpers in use, and therefore checked, in binaries that do not call them.
const _: fn(&excel::DataFile, &str, f64) = excel::DataFile::check;
const _: fn(&excel::DataFile, &str, f64) = excel::DataFile::check_complex;
const _: fn(&excel::DataFile, Workbook, &str, f64) = excel::DataFile::check_in;
const _: fn(&excel::DataFile, &str, f64) = excel::DataFile::check_without_stored_results;
const _: fn(&mut Workbook, &str, excel::Data) = excel::fill;
const _: fn() = heavy::require_heavy;
const _: fn(&[u8]) -> Parts = package::parts;
const _: fn(&[u8], &str) -> String = package::part_text;
const _: fn(&Parts) -> Vec<u8> = package::rezip;
const _: fn(&[u8], &str, Vec<u8>) -> Vec<u8> = package::with_part;
const _: fn(&[u8], &[Replacement]) -> Vec<u8> = package::with_parts;
const _: fn(&[u8], &str, Edit) -> Vec<u8> = package::edit_part;
const _: fn(&[u8], &str, &str, &str) -> Vec<u8> = package::replaced;
const _: fn(&[u8], &str, &str, &str) -> Vec<u8> = package::replaced_once;
const _: fn(&[u8]) -> Vec<String> = package::entry_names;
const _: fn(&Parts, &str) -> Vec<package::Relationship> = package::relationships;
const _: fn(&[u8]) = package::assert_package_consistent;
const _: fn() -> Vec<u8> = rich_fixture::rich_workbook;
const _: fn() -> Vec<u8> = rich_fixture::chart_sheet_workbook;
const _: [&str; 4] = [
    rich_fixture::DATA_SHEET,
    rich_fixture::NOTES_SHEET,
    rich_fixture::DRAWING_SHEET,
    rich_fixture::PIVOT_SHEET,
];
const _: fn(&Parts, &Parts, bool) -> xml_inventory::Losses = xml_inventory::losses;
