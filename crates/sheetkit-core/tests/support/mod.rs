//! Helpers shared by the integration tests; use them with `mod support;`.

use std::collections::{BTreeMap, BTreeSet};

pub mod heavy;
pub mod known_losses;
pub mod package;
pub mod rich_fixture;
pub mod xml_inventory;
pub mod xml_tree;

type Parts = BTreeMap<String, Vec<u8>>;
type KnownLosses = fn(&known_losses::Universe<'static>) -> BTreeSet<known_losses::Loss>;
type RenderLosses =
    fn(&known_losses::Universe<'static>, &BTreeSet<known_losses::Loss>) -> BTreeMap<String, String>;

// Every test binary compiles this module but calls only some of its helpers.
// These constants fix the signatures that the tests rely on, and they keep the
// helpers in use, and therefore checked, in binaries that do not call them.
const _: fn() = heavy::require_heavy;
const _: fn(&[u8]) -> Parts = package::parts;
const _: fn(&[u8], &str) -> String = package::part_text;
const _: fn(&Parts) -> Vec<u8> = package::rezip;
const _: fn(&[u8], &str, Vec<u8>) -> Vec<u8> = package::with_part;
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
const _: fn(&Parts) -> BTreeSet<(String, String)> = xml_inventory::locations;
const _: KnownLosses = known_losses::Universe::known_losses;
const _: RenderLosses = known_losses::Universe::render;
