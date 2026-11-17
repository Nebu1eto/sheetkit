//! Ranges over occupied cells, and whole-column and whole-row references,
//! through the public API.

use std::cell::Cell;

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::{Error, Result};
use sheetkit_core::formula::{
    parse_formula, CellArea, CellDataProvider, CellSnapshot, Evaluator, FormulaBudget,
    FormulaLimits, OccupiedCells,
};
use sheetkit_core::trust::Trust;
use sheetkit_core::utils::cell_ref::coordinates_to_cell_name;
use sheetkit_core::workbook::Workbook;

const ROWS: u64 = 1_048_576;
const COLUMNS: u64 = 16_384;

/// A workbook opened from a buffer, so it has the untrusted limits.
fn untrusted(wb: &Workbook) -> Workbook {
    Workbook::open_from_buffer(&wb.save_to_buffer().unwrap()).unwrap()
}

fn result(wb: &Workbook, sheet: &str, cell: &str) -> CellValue {
    match wb.get_cell_value(sheet, cell).unwrap() {
        CellValue::Formula {
            result: Some(result),
            ..
        } => *result,
        value => panic!("{sheet}!{cell} should hold a calculated formula, got {value:?}"),
    }
}

fn resource_error(error: Error) -> (String, u64, u64, bool, String) {
    let text = error.to_string();
    match error {
        Error::ResourceLimitExceeded(error) => (
            error.dimension_code().to_string(),
            error.limit(),
            error.observed(),
            error.suggests_trust(),
            text,
        ),
        other => panic!("expected a resource limit error, got {other}"),
    }
}

/// 1,000 distinct numbers at seeded positions, the four corners included,
/// with their sum, maximum and the value at each corner.
fn scattered_values() -> Vec<(u32, u32, f64)> {
    let mut state = 0x6a09_e667_f3bc_c909_u64;
    let mut cells = vec![(1, 1), (16_384, 1), (1, 1_048_576), (16_384, 1_048_576)];
    while cells.len() < 1_000 {
        state ^= state << 13;
        state ^= state >> 7;
        state ^= state << 17;
        let cell = (
            1 + (state % COLUMNS) as u32,
            1 + ((state >> 20) % ROWS) as u32,
        );
        if !cells.contains(&cell) {
            cells.push(cell);
        }
    }
    cells
        .into_iter()
        .enumerate()
        .map(|(index, (col, row))| (col, row, index as f64 + 1.0))
        .collect()
}

#[test]
fn whole_sheet_ranges_read_only_occupied_cells() {
    let values = scattered_values();
    let mut wb = Workbook::new();
    wb.new_sheet("Results").unwrap();
    for &(col, row, value) in &values {
        let cell = coordinates_to_cell_name(col, row).unwrap();
        wb.set_cell_value("Sheet1", &cell, value).unwrap();
    }
    let count = values.len() as f64;
    let sum: f64 = values.iter().map(|&(_, _, value)| value).sum();
    let blank = (ROWS * COLUMNS) as f64 - count;
    let corner = |col, row| {
        values
            .iter()
            .find(|&&(c, r, _)| (c, r) == (col, row))
            .unwrap()
            .2
    };
    let cases = [
        ("SUM(Sheet1!A:XFD)", CellValue::Number(sum)),
        ("SUM(Sheet1!A1:XFD1048576)", CellValue::Number(sum)),
        ("SUM(Sheet1!1:1048576)", CellValue::Number(sum)),
        ("COUNT(Sheet1!A:XFD)", CellValue::Number(count)),
        ("COUNTA(Sheet1!A:XFD)", CellValue::Number(count)),
        ("COUNTBLANK(Sheet1!A:XFD)", CellValue::Number(blank)),
        ("COUNTIF(Sheet1!A:XFD,\"\")", CellValue::Number(blank)),
        ("MAX(Sheet1!A:XFD)", CellValue::Number(count)),
        (
            "INDEX(Sheet1!A:XFD,1048576,16384)",
            CellValue::Number(corner(16_384, 1_048_576)),
        ),
        ("MATCH(3,Sheet1!A:A,0)", CellValue::Number(1_048_576.0)),
    ];
    for (formula, expected) in &cases {
        assert_eq!(
            wb.evaluate_formula("Results", formula).unwrap(),
            *expected,
            "{formula}"
        );
    }
    for (index, (formula, _)) in cases.iter().enumerate() {
        wb.set_cell_formula("Results", &format!("A{}", index + 1), formula)
            .unwrap();
    }
    wb.calculate_all().unwrap();
    for (index, (formula, expected)) in cases.iter().enumerate() {
        assert_eq!(
            result(&wb, "Results", &format!("A{}", index + 1)),
            *expected,
            "{formula}"
        );
    }
}

/// A snapshot that counts the calls the evaluator makes.
struct CountingProvider {
    snapshot: CellSnapshot,
    reads: Cell<u64>,
    listings: Cell<u64>,
}

impl CellDataProvider for CountingProvider {
    fn get_cell(&self, sheet: &str, col: u32, row: u32) -> CellValue {
        self.reads.set(self.reads.get() + 1);
        self.snapshot.get_cell(sheet, col, row)
    }

    fn current_sheet(&self) -> &str {
        self.snapshot.current_sheet()
    }

    fn occupied_cells(
        &self,
        sheet: &str,
        area: CellArea,
        out: &mut Vec<(u32, u32)>,
    ) -> Result<OccupiedCells> {
        self.listings.set(self.listings.get() + 1);
        self.snapshot.occupied_cells(sheet, area, out)
    }
}

#[test]
fn large_ranges_read_only_the_cells_a_provider_lists() {
    let mut snapshot = CellSnapshot::new("Sheet1".to_string());
    let mut in_columns = 0;
    let mut sum = 0.0;
    for (col, row, value) in scattered_values() {
        snapshot.set_cell("Sheet1", col, row, CellValue::Number(value));
        if col <= 104 {
            in_columns += 1;
            sum += value;
        }
    }
    snapshot.set_cell(
        "Sheet1",
        2,
        2,
        CellValue::Formula {
            expr: "1+1".to_string(),
            result: None,
        },
    );
    let provider = CountingProvider {
        snapshot,
        reads: Cell::new(0),
        listings: Cell::new(0),
    };
    // The largest area the public budget ceilings allow: 109,051,904 cells.
    let limits = FormulaLimits {
        operation_range_cells: 1 << 32,
        per_formula_read_bytes: 4 * 1024 * 1024 * 1024,
        ..FormulaLimits::secure_default()
    };
    let budget = FormulaBudget::for_calculation(limits).unwrap();
    let mut evaluator = Evaluator::with_budget(&provider, budget);
    let value = evaluator
        .eval_expr(&parse_formula("SUM(A:CZ)").unwrap())
        .unwrap();
    assert_eq!(value, CellValue::Number(sum + 2.0));
    assert_eq!(provider.listings.get(), 1);
    // Every listed cell is read once; the formula cell is one of them.
    assert_eq!(provider.reads.get(), in_columns + 1);
}

#[test]
fn whole_column_untrusted_accounting() {
    let mut source = Workbook::new();
    source.set_cell_value("Sheet1", "A1", 2.0).unwrap();
    source.set_cell_value("Sheet1", "A1048576", 3.0).unwrap();
    let wb = untrusted(&source);
    assert_eq!(wb.trust(), Trust::Untrusted);
    assert_eq!(
        wb.evaluate_formula("Sheet1", "SUM(A:A)").unwrap(),
        CellValue::Number(5.0)
    );

    let limits = FormulaLimits {
        operation_range_cells: 1_048_575,
        ..FormulaLimits::secure_default()
    };
    let (dimension, limit, observed, hinted, _) = resource_error(
        wb.evaluate_formula_with_limits("Sheet1", "SUM(A:A)", limits)
            .unwrap_err(),
    );
    assert_eq!(dimension, "range_cell_count");
    assert_eq!((limit, observed), (1_048_575, 1_048_576));
    assert!(!hinted);

    for formula in ["SUM(A:XFD)", "SUM(A1:XFD1048576)", "SUM(1:1048576)"] {
        let (dimension, limit, observed, hinted, text) =
            resource_error(wb.evaluate_formula("Sheet1", formula).unwrap_err());
        assert_eq!(dimension, "range_cell_count", "{formula}");
        assert_eq!((limit, observed), (1 << 28, ROWS * COLUMNS), "{formula}");
        assert!(hinted, "{formula}");
        assert_eq!(
            text,
            "resource limit exceeded: operation=formula_calculate category=formula \
             dimension=range_cell_count limit=268435456 observed=17179869184 stage=calculate\
             ; this is the default limit for untrusted workbooks: if the file comes from \
             a trusted source, open it as trusted",
            "{formula}"
        );
    }
}

/// Data on Sheet1 and Sheet2; every formula reads it from the Calc sheet.
fn lookup_workbook() -> Workbook {
    let mut wb = Workbook::new();
    wb.new_sheet("Sheet2").unwrap();
    wb.new_sheet("Calc").unwrap();
    for row in 1..=20_u32 {
        let key = format!("k{}", row % 4);
        wb.set_cell_value("Sheet1", &format!("A{row}"), key)
            .unwrap();
        wb.set_cell_value("Sheet1", &format!("B{row}"), f64::from(row))
            .unwrap();
        if row % 3 == 0 {
            wb.set_cell_value("Sheet1", &format!("C{row}"), f64::from(row) * 10.0)
                .unwrap();
        }
        wb.set_cell_value("Sheet2", &format!("B{row}"), f64::from(row) / 2.0)
            .unwrap();
    }
    wb.set_cell_value("Sheet1", "Z1", 7.0).unwrap();
    wb.set_cell_value("Sheet1", "XFD1", 9.0).unwrap();
    wb
}

#[test]
fn whole_column_formulas_calculate() {
    let pairs = [
        ("SUM(Sheet1!B:B)", "SUM(Sheet1!B1:B1048576)"),
        ("SUM(Sheet1!$A:$C)", "SUM(Sheet1!$A$1:$C$1048576)"),
        ("SUM(Sheet1!1:1)", "SUM(Sheet1!A1:XFD1)"),
        ("SUM(Sheet1!$1:$3)", "SUM(Sheet1!A1:XFD3)"),
        ("SUM(Sheet2!B:B)", "SUM(Sheet2!B1:B1048576)"),
        (
            "SUMIF(Sheet1!A:A,\"k1\",Sheet1!B:B)",
            "SUMIF(Sheet1!A1:A1048576,\"k1\",Sheet1!B1:B1048576)",
        ),
        (
            "COUNTIFS(Sheet1!A:A,\"k2\",Sheet1!C:C,\">0\")",
            "COUNTIFS(Sheet1!A1:A1048576,\"k2\",Sheet1!C1:C1048576,\">0\")",
        ),
        (
            "VLOOKUP(\"k3\",Sheet1!A:C,2,FALSE)",
            "VLOOKUP(\"k3\",Sheet1!A1:C1048576,2,FALSE)",
        ),
        (
            "INDEX(Sheet1!B:B,MATCH(\"k0\",Sheet1!A:A,0))",
            "INDEX(Sheet1!B1:B1048576,MATCH(\"k0\",Sheet1!A1:A1048576,0))",
        ),
        ("COUNTA(Sheet1!1:3)", "COUNTA(Sheet1!A1:XFD3)"),
        ("ROWS(Sheet1!A:A)", "ROWS(Sheet1!A1:A1048576)"),
        ("COLUMNS(Sheet1!1:1)", "COLUMNS(Sheet1!A1:XFD1)"),
        ("ROW(Sheet1!A:A)", "ROW(Sheet1!A1:A1048576)"),
    ];
    let expected = [
        210.0,
        840.0,
        17.0,
        52.0,
        105.0,
        45.0,
        2.0,
        3.0,
        4.0,
        9.0,
        1_048_576.0,
        16_384.0,
        1.0,
    ];
    let mut wb = lookup_workbook();
    for (index, ((short, explicit), expected)) in pairs.iter().zip(expected).enumerate() {
        let value = wb.evaluate_formula("Calc", short).unwrap();
        assert_eq!(value, CellValue::Number(expected), "{short}");
        assert_eq!(
            value,
            wb.evaluate_formula("Calc", explicit).unwrap(),
            "{explicit}"
        );
        wb.set_cell_formula("Calc", &format!("A{}", index + 1), short)
            .unwrap();
        wb.set_cell_formula("Calc", &format!("B{}", index + 1), explicit)
            .unwrap();
    }
    wb.calculate_all().unwrap();
    for (index, expected) in expected.into_iter().enumerate() {
        let row = index + 1;
        assert_eq!(
            result(&wb, "Calc", &format!("A{row}")),
            CellValue::Number(expected)
        );
        assert_eq!(
            result(&wb, "Calc", &format!("B{row}")),
            CellValue::Number(expected)
        );
    }

    // Untrusted workbooks calculate them too, with area accounting.
    let mut opened = untrusted(&lookup_workbook());
    for (index, (short, _)) in pairs.iter().enumerate() {
        opened
            .set_cell_formula("Calc", &format!("A{}", index + 1), short)
            .unwrap();
    }
    opened.calculate_all().unwrap();
    for (index, expected) in expected.into_iter().enumerate() {
        assert_eq!(
            result(&opened, "Calc", &format!("A{}", index + 1)),
            CellValue::Number(expected)
        );
    }
}

#[test]
fn whole_column_dependencies_order_and_cycles() {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", 1.0).unwrap();
    wb.set_cell_formula("Sheet1", "A2", "A1*2").unwrap();
    wb.set_cell_formula("Sheet1", "A3", "A2+1").unwrap();
    wb.set_cell_formula("Sheet1", "C1", "SUM(A:A)").unwrap();
    wb.set_cell_value("Sheet1", "E1", 4.0).unwrap();
    wb.set_cell_formula("Sheet1", "F1", "E1*10").unwrap();
    wb.set_cell_formula("Sheet1", "G2", "SUM(1:1)").unwrap();
    wb.calculate_all().unwrap();
    assert_eq!(result(&wb, "Sheet1", "C1"), CellValue::Number(6.0));
    // Row 1 holds A1, C1, E1 and F1: 1 + 6 + 4 + 40.
    assert_eq!(result(&wb, "Sheet1", "G2"), CellValue::Number(51.0));

    let mut cycle = Workbook::new();
    cycle.set_cell_value("Sheet1", "A1", 1.0).unwrap();
    cycle.set_cell_formula("Sheet1", "A5", "SUM(A:A)").unwrap();
    assert!(matches!(
        cycle.calculate_all(),
        Err(Error::CircularReference { .. })
    ));

    // A whole-column range charges the dependency edges of its explicit form:
    // one for the range, plus one per formula column and per formula cell.
    let edges = |formula: &str, limit: u64| {
        let mut wb = Workbook::new();
        wb.set_cell_value("Sheet1", "A1", 1.0).unwrap();
        wb.set_cell_formula("Sheet1", "A2", "A1*2").unwrap();
        wb.set_cell_formula("Sheet1", "A3", "A2+1").unwrap();
        wb.set_cell_formula("Sheet1", "C1", formula).unwrap();
        let limits = FormulaLimits {
            operation_dependency_edges: limit,
            ..FormulaLimits::secure_default()
        };
        wb.calculate_all_with_limits(limits).map_err(resource_error)
    };
    for formula in ["SUM(A:A)", "SUM(A1:A1048576)"] {
        // A2 and A3 one reference each; C1 one range, one formula column and
        // two formula cells.
        assert!(edges(formula, 6).is_ok(), "{formula}");
        let (dimension, limit, observed, _, _) = edges(formula, 5).unwrap_err();
        assert_eq!(dimension, "dependency_edge_count", "{formula}");
        assert_eq!((limit, observed), (5, 6), "{formula}");
    }
}
