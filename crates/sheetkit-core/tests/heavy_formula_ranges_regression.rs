//! Whole-column formulas over a full column, on a trusted workbook.
//!
//! Run with `SHEETKIT_HEAVY_TESTS=1 cargo test -p sheetkit-core --release
//! --features encryption --test heavy_formula_ranges_regression -- --ignored`.

#[path = "support/heavy.rs"]
mod heavy;

use sheetkit_core::cell::CellValue;
use sheetkit_core::workbook::Workbook;

const ROWS: u32 = 1_048_576;
const KEYS: u32 = 100;

fn result(wb: &Workbook, cell: &str) -> CellValue {
    match wb.get_cell_value("Calc", cell).unwrap() {
        CellValue::Formula {
            result: Some(result),
            ..
        } => *result,
        value => panic!("Calc!{cell} should hold a calculated formula, got {value:?}"),
    }
}

#[test]
#[ignore = "heavy: set SHEETKIT_HEAVY_TESTS=1 and run pnpm test:heavy:rust"]
fn heavy_trusted_whole_column_workloads() {
    heavy::require_heavy();
    let mut wb = Workbook::new();
    let data = (1..=ROWS)
        .map(|row| {
            vec![
                CellValue::Number(f64::from(row)),
                CellValue::String(format!("key{}", row % KEYS)),
            ]
        })
        .collect();
    wb.set_sheet_data("Sheet1", data, 1, 1).unwrap();
    wb.new_sheet("Calc").unwrap();
    for key in 0..KEYS {
        wb.set_cell_formula(
            "Calc",
            &format!("A{}", key + 1),
            &format!("SUMIF(Sheet1!B:B,\"key{key}\",Sheet1!A:A)"),
        )
        .unwrap();
    }
    wb.set_cell_formula("Calc", "B1", "SUM(Sheet1!A:XFD)")
        .unwrap();
    wb.set_cell_formula("Calc", "B2", "COUNTBLANK(Sheet1!A:XFD)")
        .unwrap();
    wb.set_cell_formula("Calc", "B3", "MATCH(1048576,Sheet1!A:A,0)")
        .unwrap();
    wb.calculate_all().unwrap();

    let mut sums = vec![0.0; KEYS as usize];
    for row in 1..=ROWS {
        sums[(row % KEYS) as usize] += f64::from(row);
    }
    for key in 0..KEYS {
        assert_eq!(
            result(&wb, &format!("A{}", key + 1)),
            CellValue::Number(sums[key as usize]),
            "key{key}"
        );
    }
    let total = f64::from(ROWS) * (f64::from(ROWS) + 1.0) / 2.0;
    assert_eq!(result(&wb, "B1"), CellValue::Number(total));
    let blank = 16_384.0 * f64::from(ROWS) - 2.0 * f64::from(ROWS);
    assert_eq!(result(&wb, "B2"), CellValue::Number(blank));
    assert_eq!(result(&wb, "B3"), CellValue::Number(f64::from(ROWS)));
}
