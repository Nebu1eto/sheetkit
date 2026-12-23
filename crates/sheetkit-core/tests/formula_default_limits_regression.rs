//! Common calculation workloads that must finish under the default formula
//! limits, and hostile ones that the defaults must still stop. The defaults
//! are those of untrusted workbooks; new workbooks are trusted.

use sheetkit_core::cell::CellValue;
use sheetkit_core::formula::FormulaLimits;
use sheetkit_core::workbook::Workbook;

const SHEET: &str = "Sheet1";

/// An empty workbook opened as untrusted, so it has the default limits.
fn untrusted_workbook() -> Workbook {
    let bytes = Workbook::new().save_to_buffer().unwrap();
    Workbook::open_from_buffer(&bytes).unwrap()
}

fn set(wb: &mut Workbook, cell: &str, value: impl Into<CellValue>) {
    wb.set_cell_value(SHEET, cell, value).unwrap();
}

fn formula(wb: &mut Workbook, cell: &str, text: &str) {
    wb.set_cell_formula(SHEET, cell, text).unwrap();
}

/// Returns the cached result that `calculate_all` stored in `cell`.
fn result(wb: &Workbook, cell: &str) -> CellValue {
    match wb.get_cell_value(SHEET, cell).unwrap() {
        CellValue::Formula {
            result: Some(result),
            ..
        } => *result,
        value => panic!("{cell} should hold a calculated formula, got {value:?}"),
    }
}

/// `count` VLOOKUPs over a `rows`-row two-column table.
fn vlookup_workload(rows: u32, count: u32) {
    let mut wb = untrusted_workbook();
    for row in 1..=rows {
        set(&mut wb, &format!("A{row}"), format!("k{row}"));
        set(&mut wb, &format!("B{row}"), f64::from(row));
    }
    for row in 1..=count {
        let key = (row - 1) % rows + 1;
        formula(
            &mut wb,
            &format!("C{row}"),
            &format!("VLOOKUP(\"k{key}\",$A$1:$B${rows},2,FALSE)"),
        );
    }
    wb.calculate_all().unwrap();
    assert_eq!(result(&wb, "C1"), CellValue::Number(1.0));
    let last = (count - 1) % rows + 1;
    assert_eq!(
        result(&wb, &format!("C{count}")),
        CellValue::Number(f64::from(last))
    );
}

#[test]
fn vlookups_over_a_500_row_table() {
    // Previously stopped at 131,072 range cells, on the 132nd formula.
    vlookup_workload(500, 500);
}

#[test]
fn vlookups_over_a_2000_row_table() {
    // Previously charged 8,000,000 dependency edges against 524,288.
    vlookup_workload(2_000, 2_000);
}

#[test]
fn countifs_over_1000_rows() {
    let mut wb = untrusted_workbook();
    for row in 1..=1_000 {
        set(&mut wb, &format!("A{row}"), format!("k{}", row % 10));
    }
    for row in 1..=1_000 {
        formula(
            &mut wb,
            &format!("B{row}"),
            &format!("COUNTIF($A$1:$A$1000,\"k{}\")", row % 10),
        );
    }
    wb.calculate_all().unwrap();
    assert_eq!(result(&wb, "B1"), CellValue::Number(100.0));
    assert_eq!(result(&wb, "B1000"), CellValue::Number(100.0));
}

#[test]
fn index_match_over_1000_rows_of_long_text() {
    let mut wb = untrusted_workbook();
    for row in 1..=1_000 {
        set(&mut wb, &format!("A{row}"), format!("{row:0>200}"));
        set(&mut wb, &format!("B{row}"), f64::from(row));
    }
    for row in 1..=1_000 {
        formula(
            &mut wb,
            &format!("C{row}"),
            &format!("INDEX($B$1:$B$1000,MATCH(A{row},$A$1:$A$1000,0))"),
        );
    }
    wb.calculate_all().unwrap();
    assert_eq!(result(&wb, "C1"), CellValue::Number(1.0));
    assert_eq!(result(&wb, "C1000"), CellValue::Number(1_000.0));
}

#[test]
fn wildcard_countifs_over_long_text() {
    // 1,100 formulas over 100 cells of 200 characters copy about 22 MB of
    // text and do about 89 million matcher steps.
    let mut wb = untrusted_workbook();
    let text = format!("x{}", "y".repeat(199));
    for row in 1..=100 {
        set(&mut wb, &format!("A{row}"), text.as_str());
    }
    for row in 1..=1_100 {
        formula(&mut wb, &format!("B{row}"), "COUNTIF($A$1:$A$100,\"x*\")");
    }
    wb.calculate_all().unwrap();
    assert_eq!(result(&wb, "B1100"), CellValue::Number(100.0));
}

#[test]
fn running_sum_over_5000_rows() {
    // Each range was charged as one dependency edge per cell, so the
    // column cost n * (n + 1) / 2 edges.
    let mut wb = untrusted_workbook();
    for row in 1..=5_000 {
        set(&mut wb, &format!("B{row}"), 1.0);
        formula(&mut wb, &format!("C{row}"), &format!("SUM($B$1:B{row})"));
    }
    wb.calculate_all().unwrap();
    assert_eq!(result(&wb, "C5000"), CellValue::Number(5_000.0));
}

#[test]
fn running_total_column_over_100000_rows() {
    let mut wb = untrusted_workbook();
    set(&mut wb, "B1", 1.0);
    formula(&mut wb, "C1", "B1");
    for row in 2..=100_000 {
        set(&mut wb, &format!("B{row}"), 1.0);
        formula(&mut wb, &format!("C{row}"), &format!("C{}+B{row}", row - 1));
    }
    wb.calculate_all().unwrap();
    assert_eq!(result(&wb, "C100000"), CellValue::Number(100_000.0));
}

/// Two hundred million range cells: too slow for a debug test run.
/// Run with `cargo test --release --test formula_default_limits_regression
/// -- --ignored`.
#[test]
#[ignore = "release-only workload; see the doc comment"]
fn sumifs_over_10000_rows() {
    let mut wb = untrusted_workbook();
    for row in 1..=10_000 {
        set(&mut wb, &format!("A{row}"), format!("key{}", row % 100));
        set(&mut wb, &format!("B{row}"), 1.0);
    }
    for row in 1..=10_000 {
        formula(
            &mut wb,
            &format!("C{row}"),
            &format!("SUMIF($A$1:$A$10000,\"key{}\",$B$1:$B$10000)", row % 100),
        );
    }
    wb.calculate_all().unwrap();
    assert_eq!(result(&wb, "C10000"), CellValue::Number(100.0));
}

#[test]
fn ranges_over_formula_cells_still_charge_their_edges() {
    // A running sum over a formula column needs n * (n + 1) / 2 real
    // edges; a tight edge limit must stop it before evaluation.
    let mut wb = untrusted_workbook();
    for row in 1..=100 {
        formula(&mut wb, &format!("A{row}"), "1");
        formula(&mut wb, &format!("B{row}"), &format!("SUM($A$1:A{row})"));
    }
    let limits = FormulaLimits {
        operation_dependency_edges: 1_000,
        ..FormulaLimits::secure_default()
    };
    let error = wb.calculate_all_with_limits(limits).unwrap_err();
    assert_eq!(
        error.resource_metadata().unwrap().dimension_code(),
        "dependency_edge_count"
    );
    wb.calculate_all().unwrap();
    assert_eq!(result(&wb, "B100"), CellValue::Number(100.0));
}

#[test]
fn many_large_ranges_stop_at_the_cumulative_range_limit() {
    let mut wb = untrusted_workbook();
    set(&mut wb, "A1", 1.0);
    for row in 1..=50 {
        formula(&mut wb, &format!("B{row}"), "SUM(A1:A10000)");
    }
    let limits = FormulaLimits {
        operation_range_cells: 49 * 10_000,
        ..FormulaLimits::secure_default()
    };
    let error = wb.calculate_all_with_limits(limits).unwrap_err();
    let metadata = error.resource_metadata().unwrap();
    assert_eq!(metadata.dimension_code(), "range_cell_count");
    assert_eq!((metadata.limit(), metadata.observed()), (490_000, 500_000));
}

// -- Formula text and string output --

/// A 30-byte formula with four relative references.
const FILL_FORMULA: &str = "IF(A2>=0,ROUND(A2*B2,2),C2-D2)";

fn fill_formula_rows(rows: u32) {
    assert_eq!(FILL_FORMULA.len(), 30);
    let mut wb = untrusted_workbook();
    let last = rows + 1;
    wb.fill_formula(SHEET, &format!("F2:F{last}"), FILL_FORMULA)
        .unwrap();
    match wb.get_cell_value(SHEET, &format!("F{last}")).unwrap() {
        CellValue::Formula { expr, .. } => assert_eq!(
            expr,
            format!("IF(A{last}>=0,ROUND(A{last}*B{last},2),C{last}-D{last})")
        ),
        value => panic!("F{last} should hold a formula, got {value:?}"),
    }
}

#[test]
fn fill_formula_over_200000_rows() {
    // Scanning charged 30 bytes three times per row against 4 MiB, so the
    // fill stopped after about 46,600 rows.
    fill_formula_rows(200_000);
}

/// A whole-column fill: too slow for a debug test run. Run with
/// `cargo test --release --test formula_default_limits_regression --
/// --ignored`.
#[test]
#[ignore = "release-only workload; see the doc comment"]
fn fill_formula_over_a_whole_column() {
    fill_formula_rows(1_048_575);
}

/// `count` formulas joining two copies of a 40-character text cell.
fn concatenation_workload(count: u32, limits: FormulaLimits) {
    let mut wb = untrusted_workbook();
    for row in 1..=count {
        set(&mut wb, &format!("A{row}"), format!("{row:0>40}"));
        formula(&mut wb, &format!("B{row}"), &format!("A{row}&\"-\"&A{row}"));
    }
    wb.calculate_all_with_limits(limits).unwrap();
    let text = format!("{count:0>40}");
    assert_eq!(
        result(&wb, &format!("B{count}")),
        CellValue::String(format!("{text}-{text}"))
    );
}

#[test]
fn concatenation_formulas_over_200000_rows() {
    // Each formula produces about 200 bytes of strings, intermediates
    // included, so the column needed about 40 MB against 16 MiB.
    concatenation_workload(200_000, FormulaLimits::secure_default());
}

/// One million formulas: too slow for a debug test run. Run with
/// `cargo test --release --test formula_default_limits_regression --
/// --ignored`.
#[test]
#[ignore = "release-only workload; see the doc comment"]
fn concatenation_formulas_over_1000000_rows() {
    // Five nodes per formula: 5,000,000 nodes, which stopped at 2,097,152.
    concatenation_workload(1_000_000, FormulaLimits::secure_default());
}

/// One million formulas of eleven nodes. Run with `cargo test --release
/// --test formula_default_limits_regression -- --ignored`.
#[test]
#[ignore = "release-only workload; see the doc comment"]
fn eleven_node_formulas_over_1000000_rows() {
    let mut wb = untrusted_workbook();
    for row in 1..=1_000_000 {
        set(&mut wb, &format!("A{row}"), 2.0);
        set(&mut wb, &format!("B{row}"), 3.0);
    }
    wb.fill_formula(SHEET, "F1:F1000000", "IF(A1>=0,ROUND(A1*B1,2),C1-D1)")
        .unwrap();
    wb.calculate_all().unwrap();
    assert_eq!(result(&wb, "F1000000"), CellValue::Number(6.0));
}

fn output_limit_error(error: sheetkit_core::error::Error) -> (u64, u64) {
    let metadata = error.resource_metadata().unwrap();
    assert_eq!(metadata.operation_code(), "formula_calculate");
    assert_eq!(metadata.dimension_code(), "output_bytes");
    (metadata.limit(), metadata.observed())
}

#[test]
fn excel_sized_text_results_fit_one_value() {
    let wb = untrusted_workbook();
    // 32,767 UTF-16 units is Excel's maximum; these characters take 3 bytes per
    // unit and 4 bytes per two units in UTF-8.
    for (formula, bytes) in [
        ("REPT(\"x\",32767)", 32_767),
        ("REPT(\"\u{AC00}\",32767)", 3 * 32_767),
        (
            "SUBSTITUTE(REPT(\"a\",16383),\"a\",\"\u{1F600}\")",
            4 * 16_383,
        ),
    ] {
        match wb.evaluate_formula(SHEET, formula).unwrap() {
            CellValue::String(text) => assert_eq!(text.len(), bytes, "{formula}"),
            value => panic!("{formula} should return text, got {value:?}"),
        }
    }
}

#[test]
fn one_text_value_is_capped_at_the_per_formula_output_limit() {
    // No text value reaches the default: 32,767 units take at most 98,301 bytes.
    let default = FormulaLimits::secure_default().per_formula_output_bytes;
    assert_eq!(default, 1024 * 1024);
    let cap = 60_000;
    let limits = FormulaLimits {
        per_formula_output_bytes: cap,
        ..FormulaLimits::secure_default()
    };
    let exact = "SUBSTITUTE(REPT(\"a\",20000),\"a\",\"\u{AC00}\")";
    let more = "SUBSTITUTE(REPT(\"a\",20000)&\"c\",\"a\",\"\u{AC00}\")";
    let wb = untrusted_workbook();
    let text = wb
        .evaluate_formula_with_limits(SHEET, exact, limits)
        .unwrap();
    assert_eq!(text, CellValue::String("\u{AC00}".repeat(20_000)));
    let error = wb
        .evaluate_formula_with_limits(SHEET, more, limits)
        .unwrap_err();
    assert_eq!(output_limit_error(error), (cap, cap + 1));

    // A calculation stops at the same value instead of caching it.
    let mut wb = untrusted_workbook();
    formula(&mut wb, "A1", more);
    let error = wb.calculate_all_with_limits(limits).unwrap_err();
    assert_eq!(output_limit_error(error), (cap, cap + 1));
}

#[test]
fn joining_text_is_capped_at_the_per_formula_output_limit() {
    let cap = 60_000;
    let limits = FormulaLimits {
        per_formula_output_bytes: cap,
        ..FormulaLimits::secure_default()
    };
    let mut wb = untrusted_workbook();
    set(&mut wb, "A1", "\u{AC00}".repeat(10_000));
    match wb
        .evaluate_formula_with_limits(SHEET, "CONCAT(A1,A1)", limits)
        .unwrap()
    {
        CellValue::String(text) => assert_eq!(text.len(), 60_000),
        value => panic!("CONCAT should return text, got {value:?}"),
    }
    for formula in [
        "CONCAT(A1,A1,A1)",
        "CONCATENATE(A1,A1,A1)",
        "CONCAT(A1,A1)&A1",
    ] {
        let error = wb
            .evaluate_formula_with_limits(SHEET, formula, limits)
            .unwrap_err();
        assert_eq!(output_limit_error(error), (cap, 90_000), "{formula}");
    }
}

#[test]
fn self_substitution_is_refused_before_allocation() {
    // 32,767 replacements of 32,767 bytes would build a 1 GiB string. Excel gives
    // #VALUE!, and so does every one of many such formulas, soon.
    let mut wb = untrusted_workbook();
    set(&mut wb, "A1", "x".repeat(32_767));
    for row in 1..=1_000 {
        formula(&mut wb, &format!("B{row}"), "SUBSTITUTE(A1,\"x\",A1)");
    }
    let start = std::time::Instant::now();
    wb.calculate_all().unwrap();
    assert!(start.elapsed() < std::time::Duration::from_secs(60));
    assert_eq!(
        result(&wb, "B1000"),
        CellValue::Error("#VALUE!".to_string())
    );
}

#[test]
fn string_churn_stops_at_the_cumulative_output_limit() {
    // Each formula builds and discards a value, so it holds almost nothing, but
    // all of them produce more than the limit.
    let cap = 64 * 1024 * 1024;
    let limits = FormulaLimits {
        operation_output_bytes: cap,
        ..FormulaLimits::secure_default()
    };
    let default = FormulaLimits::secure_default().operation_output_bytes;
    assert_eq!(default, 1024 * 1024 * 1024);
    let mut wb = untrusted_workbook();
    for row in 1..=1_100 {
        let text = "LEN(SUBSTITUTE(REPT(\"a\",32767),\"a\",\"\u{AC00}\"))";
        formula(&mut wb, &format!("A{row}"), text);
    }
    let error = wb.calculate_all_with_limits(limits).unwrap_err();
    let (limit, observed) = output_limit_error(error);
    assert_eq!(limit, cap);
    assert!(observed > limit);
    // Nothing was cached.
    assert!(matches!(
        wb.get_cell_value(SHEET, "A1").unwrap(),
        CellValue::Formula { result: None, .. }
    ));
}

#[test]
fn per_formula_output_limit_is_exact() {
    let wb = untrusted_workbook();
    let limits = |bytes| FormulaLimits {
        per_formula_output_bytes: bytes,
        ..FormulaLimits::secure_default()
    };
    assert_eq!(
        wb.evaluate_formula_with_limits(SHEET, "\"abc\"&\"de\"", limits(5))
            .unwrap(),
        CellValue::String("abcde".to_string())
    );
    let error = wb
        .evaluate_formula_with_limits(SHEET, "\"abc\"&\"de\"", limits(4))
        .unwrap_err();
    assert_eq!(output_limit_error(error), (4, 5));
}

/// Three formulas of 9 bytes; each produces 8 bytes of strings: two
/// 2-byte literals and the 4-byte result.
fn three_small_concatenations() -> Workbook {
    let mut wb = untrusted_workbook();
    for cell in ["A1", "A2", "A3"] {
        formula(&mut wb, cell, "\"ab\"&\"cd\"");
    }
    wb
}

#[test]
fn operation_output_limit_is_exact() {
    let limits = |bytes| FormulaLimits {
        operation_output_bytes: bytes,
        ..FormulaLimits::secure_default()
    };
    let mut wb = three_small_concatenations();
    let error = wb.calculate_all_with_limits(limits(23)).unwrap_err();
    assert_eq!(output_limit_error(error), (23, 24));
    wb.calculate_all_with_limits(limits(24)).unwrap();
    assert_eq!(result(&wb, "A3"), CellValue::String("abcd".to_string()));
}

#[test]
fn operation_input_limit_is_exact_for_calculation_and_fill() {
    let limits = |bytes| FormulaLimits {
        operation_input_bytes: bytes,
        ..FormulaLimits::secure_default()
    };
    let input_error = |error: sheetkit_core::error::Error| {
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.dimension_code(), "input_bytes");
        (metadata.limit(), metadata.observed())
    };

    let mut wb = three_small_concatenations();
    let error = wb.calculate_all_with_limits(limits(26)).unwrap_err();
    assert_eq!(input_error(error), (26, 27));
    wb.calculate_all_with_limits(limits(27)).unwrap();

    // A fill scans the formula three times per row after the first: 30
    // bytes * (3 * 10 - 2) for ten rows.
    let mut wb = untrusted_workbook();
    let error = wb
        .fill_formula_with_limits(SHEET, "F2:F11", FILL_FORMULA, limits(839))
        .unwrap_err();
    assert_eq!(input_error(error), (839, 840));
    wb.fill_formula_with_limits(SHEET, "F2:F11", FILL_FORMULA, limits(840))
        .unwrap();
}

#[test]
fn text_limit_ceilings_are_enforced() {
    use sheetkit_core::formula::FormulaBudget;
    const MIB: u64 = 1024 * 1024;
    const GIB: u64 = 1024 * MIB;
    for (limits, over, dimension) in [
        (
            FormulaLimits {
                per_formula_output_bytes: 64 * MIB,
                ..FormulaLimits::secure_default()
            },
            FormulaLimits {
                per_formula_output_bytes: 64 * MIB + 1,
                ..FormulaLimits::secure_default()
            },
            "output_bytes",
        ),
        (
            FormulaLimits {
                operation_output_bytes: 16 * GIB,
                ..FormulaLimits::secure_default()
            },
            FormulaLimits {
                operation_output_bytes: 16 * GIB + 1,
                ..FormulaLimits::secure_default()
            },
            "output_bytes",
        ),
        (
            FormulaLimits {
                operation_input_bytes: 4 * GIB,
                ..FormulaLimits::secure_default()
            },
            FormulaLimits {
                operation_input_bytes: 4 * GIB + 1,
                ..FormulaLimits::secure_default()
            },
            "input_bytes",
        ),
    ] {
        FormulaBudget::for_calculation(limits).unwrap();
        FormulaBudget::for_mutation(limits).unwrap();
        let error = FormulaBudget::for_calculation(over).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.stage_code(), Some("validate"));
        assert_eq!(metadata.dimension_code(), dimension);
        assert_eq!(metadata.observed(), metadata.limit() + 1);
        let mut wb = untrusted_workbook();
        assert!(wb.calculate_all_with_limits(over).is_err());
    }
}

#[test]
fn results_are_written_back_and_read_by_later_formulas() {
    let mut wb = untrusted_workbook();
    wb.new_sheet("Other").unwrap();
    // Listed so that dependents come before what they read.
    formula(&mut wb, "A3", "LEN(A2)");
    formula(&mut wb, "A2", "A1&\"e\"");
    formula(&mut wb, "A1", "\"abc\"&\"d\"");
    formula(&mut wb, "B1", "1+");
    formula(&mut wb, "B2", "ISERROR(B1)");
    formula(&mut wb, "B3", "A3*2");
    formula(&mut wb, "B4", "A3>4");
    wb.set_cell_formula("Other", "A1", "Sheet1!A2&\"!\"")
        .unwrap();
    wb.set_cell_formula("Other", "A2", "LEN(A1)").unwrap();

    let expected = [
        ("A1", CellValue::String("abcd".to_string())),
        ("A2", CellValue::String("abcde".to_string())),
        ("A3", CellValue::Number(5.0)),
        ("B1", CellValue::Error("#VALUE!".to_string())),
        ("B2", CellValue::Bool(true)),
        ("B3", CellValue::Number(10.0)),
        ("B4", CellValue::Bool(true)),
    ];
    let other = |wb: &Workbook, cell: &str| match wb.get_cell_value("Other", cell).unwrap() {
        CellValue::Formula {
            result: Some(result),
            ..
        } => *result,
        value => panic!("Other!{cell} should hold a result, got {value:?}"),
    };
    // A second run overwrites the cached values with equal ones.
    for _ in 0..2 {
        wb.calculate_all().unwrap();
        for (cell, value) in &expected {
            assert_eq!(&result(&wb, cell), value, "{cell}");
        }
        assert_eq!(other(&wb, "A1"), CellValue::String("abcde!".to_string()));
        assert_eq!(other(&wb, "A2"), CellValue::Number(6.0));
    }

    // Changing an input changes every dependent result.
    formula(&mut wb, "A1", "\"x\"");
    wb.calculate_all().unwrap();
    assert_eq!(result(&wb, "A2"), CellValue::String("xe".to_string()));
    assert_eq!(result(&wb, "B3"), CellValue::Number(4.0));
    assert_eq!(result(&wb, "B4"), CellValue::Bool(false));
    assert_eq!(other(&wb, "A2"), CellValue::Number(3.0));

    let saved = wb.save_to_buffer().unwrap();
    let reopened = Workbook::open_from_buffer(&saved).unwrap();
    assert_eq!(result(&reopened, "A2"), CellValue::String("xe".to_string()));
    assert_eq!(
        result(&reopened, "B1"),
        CellValue::Error("#VALUE!".to_string())
    );
}

#[test]
fn formula_count_is_checked_before_any_formula_is_parsed() {
    // Two queue operations per formula cell, invalid ones included.
    let limits = |queue_ops, ast_nodes| FormulaLimits {
        operation_ready_queue_ops: queue_ops,
        operation_ast_nodes: ast_nodes,
        ..FormulaLimits::secure_default()
    };
    let mut wb = three_small_concatenations();
    formula(&mut wb, "A4", "1+");
    // The node limit would stop the second formula, but the count check
    // comes first and reports the whole count.
    let error = wb.calculate_all_with_limits(limits(7, 1)).unwrap_err();
    let metadata = error.resource_metadata().unwrap();
    assert_eq!(metadata.dimension_code(), "operation_count");
    assert_eq!((metadata.limit(), metadata.observed()), (7, 8));
    assert!(matches!(
        wb.get_cell_value(SHEET, "A1").unwrap(),
        CellValue::Formula { result: None, .. }
    ));
    wb.calculate_all_with_limits(limits(8, 9)).unwrap();
    assert_eq!(result(&wb, "A3"), CellValue::String("abcd".to_string()));
    assert_eq!(result(&wb, "A4"), CellValue::Error("#VALUE!".to_string()));
}

#[test]
fn operation_ast_node_limit_is_exact() {
    // Each formula has three nodes: two literals joined by one operator.
    let limits = |nodes| FormulaLimits {
        operation_ast_nodes: nodes,
        ..FormulaLimits::secure_default()
    };
    let mut wb = three_small_concatenations();
    let error = wb.calculate_all_with_limits(limits(8)).unwrap_err();
    let metadata = error.resource_metadata().unwrap();
    assert_eq!(metadata.dimension_code(), "node_count");
    assert_eq!((metadata.limit(), metadata.observed()), (8, 9));
    wb.calculate_all_with_limits(limits(9)).unwrap();
}

#[test]
fn formula_count_ceilings_are_enforced() {
    use sheetkit_core::formula::FormulaBudget;
    for (over, dimension) in [
        (
            FormulaLimits {
                operation_ast_nodes: (1 << 26) + 1,
                ..FormulaLimits::secure_default()
            },
            "node_count",
        ),
        (
            FormulaLimits {
                operation_tokens: (1 << 32) + 1,
                ..FormulaLimits::secure_default()
            },
            "token_count",
        ),
        (
            FormulaLimits {
                operation_ready_queue_ops: (1 << 25) + 1,
                ..FormulaLimits::secure_default()
            },
            "operation_count",
        ),
    ] {
        let error = FormulaBudget::for_calculation(over).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.stage_code(), Some("validate"));
        assert_eq!(metadata.dimension_code(), dimension);
        assert_eq!(metadata.observed(), metadata.limit() + 1);
    }
    FormulaBudget::for_calculation(FormulaLimits {
        operation_ast_nodes: 1 << 26,
        operation_tokens: 1 << 32,
        operation_ready_queue_ops: 1 << 25,
        ..FormulaLimits::secure_default()
    })
    .unwrap();
}

/// The workload of `sumifs_over_10000_rows` over whole columns, on a
/// trusted workbook: each range reads its 10,000 values, not its
/// 1,048,576-cell area. Untrusted, the area of 20,000 whole-column ranges
/// would exceed the cumulative range limit. Release-only like that test.
#[test]
#[ignore = "release-only workload; see the doc comment"]
fn sumif_whole_columns_over_10000_rows() {
    let mut wb = Workbook::new();
    for row in 1..=10_000 {
        set(&mut wb, &format!("A{row}"), format!("key{}", row % 100));
        set(&mut wb, &format!("B{row}"), 1.0);
    }
    for row in 1..=10_000 {
        formula(
            &mut wb,
            &format!("C{row}"),
            &format!("SUMIF($A:$A,\"key{}\",$B:$B)", row % 100),
        );
    }
    wb.calculate_all().unwrap();
    assert_eq!(result(&wb, "C10000"), CellValue::Number(100.0));
}
