//! Regression tests for formula reference rewriting cost: structural edits
//! must rewrite stored formulas in time linear in their length, whatever
//! apostrophes they contain.

mod support;

use std::time::{Duration, Instant};

use sheetkit_core::cell::CellValue;
use sheetkit_core::workbook::Workbook;
use support::package::replaced;

const PLACEHOLDER: &str = "PLACEHOLDER()";

/// Quadratic rewriting needs minutes per edit on these inputs; linear
/// rewriting needs milliseconds. The bound only separates the two.
const GENEROUS_BOUND: Duration = Duration::from_secs(60);

fn formula(wb: &Workbook, sheet: &str, cell: &str) -> String {
    match wb.get_cell_value(sheet, cell).unwrap() {
        CellValue::Formula { expr, .. } => expr,
        other => panic!("expected formula at {sheet}!{cell}, got {other:?}"),
    }
}

/// Saves a workbook whose cell `Sheet1!A1` and defined name `Hostile` hold
/// `hostile` as stored formula text, bypassing the formula input limits of
/// the mutation API exactly as a file on disk would.
fn package_with_stored_formula(hostile: &str) -> Vec<u8> {
    let mut wb = Workbook::new();
    wb.new_sheet("Other Sheet").unwrap();
    wb.set_cell_formula("Sheet1", "A1", PLACEHOLDER).unwrap();
    wb.set_cell_formula("Sheet1", "B3", "'Other Sheet'!B2+A3+Sheet1!$A$4")
        .unwrap();
    wb.set_cell_formula("Other Sheet", "C1", "SUM(Sheet1!A2:A5)+'Sheet1'!B2")
        .unwrap();
    wb.set_defined_name("Hostile", PLACEHOLDER, None, None)
        .unwrap();
    let buffer = wb.save_to_buffer().unwrap();

    let buffer = replaced(&buffer, "xl/worksheets/sheet1.xml", PLACEHOLDER, hostile);
    replaced(&buffer, "xl/workbook.xml", PLACEHOLDER, hostile)
}

fn hostile_formulas() -> Vec<String> {
    vec![
        // One run of apostrophes.
        "'".repeat(200_000),
        // Even runs that never close a quoted name.
        "''a".repeat(70_000),
        // Even runs ending in a quoted name followed by a second sheet that
        // never closes.
        format!("{}':{}", "''a".repeat(35_000), "''b".repeat(35_000)),
        // Unquoted first sheets followed by never-closing quoted second sheets.
        "a:''a".repeat(40_000),
    ]
}

#[test]
fn structural_edits_rewrite_apostrophe_heavy_formulas_in_linear_time() {
    for hostile in hostile_formulas() {
        let mut wb = Workbook::open_from_buffer(&package_with_stored_formula(&hostile)).unwrap();
        let started = Instant::now();
        wb.insert_rows("Sheet1", 1, 1).unwrap();
        wb.insert_cols("Sheet1", "A", 1).unwrap();
        wb.remove_row("Sheet1", 1).unwrap();
        wb.remove_col("Sheet1", "A").unwrap();
        wb.duplicate_row("Sheet1", 1).unwrap();
        let elapsed = started.elapsed();
        assert!(
            elapsed < GENEROUS_BOUND,
            "structural edits took {elapsed:?} on a {}-byte formula",
            hostile.len()
        );

        assert_eq!(formula(&wb, "Sheet1", "A1"), hostile);
        assert_eq!(formula(&wb, "Sheet1", "A2"), hostile);
        assert_eq!(
            wb.get_defined_name("Hostile", None).unwrap().unwrap().value,
            hostile
        );
        assert_eq!(
            formula(&wb, "Sheet1", "B4"),
            "'Other Sheet'!B2+A4+Sheet1!$A$5"
        );
        assert_eq!(
            formula(&wb, "Other Sheet", "C1"),
            "SUM(Sheet1!A3:A6)+'Sheet1'!B3"
        );
    }
}
