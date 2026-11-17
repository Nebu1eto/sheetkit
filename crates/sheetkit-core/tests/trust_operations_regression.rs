//! Trust levels applied to workbook operations: formulas, traversal,
//! rendering, CSV and raw buffers. Untrusted workbooks keep the default
//! limits, trusted workbooks lift SheetKit's quantity limits but keep the
//! Excel and stack bounds, and explicit per-call limits always win.

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::formula::FormulaLimits;
use sheetkit_core::output::{
    serialize_csv_with_limit, serialize_csv_with_policy, CsvFormulaPolicy, MAX_CSV_OUTPUT_BYTES,
};
use sheetkit_core::pivot::{AggregateFunction, PivotDataField, PivotField, PivotTableConfig};
use sheetkit_core::render::RenderOptions;
use sheetkit_core::resource::ResourceDimension;
use sheetkit_core::traversal::{
    TraversalLimits, DEFAULT_MAX_COLUMNS, DEFAULT_MAX_OUTPUT_BYTES, DEFAULT_MAX_ROWS,
};
use sheetkit_core::workbook::{OpenOptions, Workbook};
use sheetkit_core::Trust;

const HINT: &str = "; this is the default limit for untrusted workbooks: if the file comes from a trusted source, open it as trusted";

fn opened(wb: &Workbook, trust: Trust) -> Workbook {
    let bytes = wb.save_to_buffer().unwrap();
    Workbook::open_from_buffer_with_options(&bytes, &OpenOptions::new().trust(trust)).unwrap()
}

fn binary_chain(operators: usize) -> String {
    format!("1{}", "+1".repeat(operators))
}

fn nesting(depth: usize) -> String {
    format!("{}1{}", "(".repeat(depth), ")".repeat(depth))
}

fn limit_error(error: Error) -> (ResourceDimension, u64, bool, String) {
    let text = error.to_string();
    match error {
        Error::ResourceLimitExceeded(metadata) => (
            metadata.dimension(),
            metadata.limit(),
            metadata.suggests_trust(),
            text,
        ),
        other => panic!("expected a resource limit error, got {other}"),
    }
}

fn data_workbook(rows: u32) -> Workbook {
    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "A1", "Region").unwrap();
    wb.set_cell_value("Sheet1", "B1", "Sales").unwrap();
    for row in 2..=rows {
        wb.set_cell_value("Sheet1", &format!("A{row}"), "North")
            .unwrap();
        wb.set_cell_value("Sheet1", &format!("B{row}"), f64::from(row))
            .unwrap();
    }
    wb
}

fn pivot_config() -> PivotTableConfig {
    PivotTableConfig {
        name: "Pivot1".to_string(),
        source_sheet: "Sheet1".to_string(),
        source_range: "A1:B6".to_string(),
        target_sheet: "Sheet1".to_string(),
        target_cell: "E1".to_string(),
        rows: vec![PivotField {
            name: "Region".to_string(),
        }],
        columns: vec![],
        data: vec![PivotDataField {
            name: "Sales".to_string(),
            function: AggregateFunction::Sum,
            display_name: None,
        }],
    }
}

fn render_options() -> RenderOptions {
    RenderOptions {
        sheet_name: "Sheet1".to_string(),
        ..RenderOptions::default()
    }
}

fn cell_limits(max_cells: u64) -> TraversalLimits {
    TraversalLimits::new(
        DEFAULT_MAX_ROWS,
        DEFAULT_MAX_COLUMNS,
        max_cells,
        DEFAULT_MAX_OUTPUT_BYTES,
    )
    .unwrap()
}

/// Runs `f` on a thread with an 8 MiB stack. Evaluating a 600-operator
/// chain recurses about 600 levels; unoptimized test builds need more than
/// the 2 MiB default test thread stack for that (release builds evaluate
/// the full 1,024-level recursion cap in 512 KiB).
fn with_large_stack(f: impl FnOnce() + Send + 'static) {
    std::thread::Builder::new()
        .stack_size(8 * 1024 * 1024)
        .spawn(f)
        .unwrap()
        .join()
        .unwrap();
}

#[test]
fn trusted_formula_limits_follow_the_table() {
    with_large_stack(trusted_formula_limits_follow_the_table_body);
}

fn trusted_formula_limits_follow_the_table_body() {
    let untrusted = opened(&Workbook::new(), Trust::Untrusted);
    let trusted = Workbook::new();
    assert_eq!(trusted.trust(), Trust::Trusted);

    // Binary chain: 512 untrusted, 4,096 trusted.
    let chain = binary_chain(600);
    assert_eq!(
        trusted.evaluate_formula("Sheet1", &chain).unwrap(),
        CellValue::Number(601.0)
    );
    let (dimension, limit, hinted, text) =
        limit_error(untrusted.evaluate_formula("Sheet1", &chain).unwrap_err());
    assert_eq!(dimension, ResourceDimension::NestingDepth);
    assert_eq!(limit, 512);
    assert!(hinted);
    assert!(text.ends_with(HINT), "{text}");
    let (_, limit, hinted, _) = limit_error(
        trusted
            .evaluate_formula("Sheet1", &binary_chain(4_097))
            .unwrap_err(),
    );
    assert_eq!(limit, 4_096);
    assert!(!hinted);

    // Nesting: 64 untrusted, 128 trusted (stack bound).
    assert_eq!(
        trusted.evaluate_formula("Sheet1", &nesting(100)).unwrap(),
        CellValue::Number(1.0)
    );
    let (_, limit, hinted, _) = limit_error(
        untrusted
            .evaluate_formula("Sheet1", &nesting(100))
            .unwrap_err(),
    );
    assert_eq!(limit, 64);
    assert!(hinted);
    let (dimension, limit, hinted, text) = limit_error(
        trusted
            .evaluate_formula("Sheet1", &nesting(129))
            .unwrap_err(),
    );
    assert_eq!(dimension, ResourceDimension::NestingDepth);
    assert_eq!(limit, 128);
    assert!(!hinted);
    assert!(!text.ends_with(HINT));

    // The per-formula input size (32,768 bytes) stays under Trusted.
    let long = format!("\"{}\"", "x".repeat(32_768));
    let (dimension, limit, hinted, _) =
        limit_error(trusted.evaluate_formula("Sheet1", &long).unwrap_err());
    assert_eq!(dimension, ResourceDimension::InputBytes);
    assert_eq!(limit, 32_768);
    assert!(!hinted);

    // Formula mutation and calculation inherit the same limits.
    let mut trusted = Workbook::new();
    trusted.set_cell_formula("Sheet1", "A1", &chain).unwrap();
    trusted.calculate_all().unwrap();
    assert_eq!(
        trusted.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::Formula {
            expr: chain.clone(),
            result: Some(Box::new(CellValue::Number(601.0))),
        }
    );
    let mut untrusted = opened(&trusted, Trust::Untrusted);
    let (_, limit, hinted, _) = limit_error(untrusted.calculate_all().unwrap_err());
    assert_eq!(limit, 512);
    assert!(hinted);
    untrusted.set_trust(Trust::Trusted).unwrap();
    untrusted.calculate_all().unwrap();
}

#[test]
fn untrusted_operations_keep_default_limits() {
    let untrusted = opened(&data_workbook(6), Trust::Untrusted);
    assert_eq!(
        untrusted.default_formula_limits(),
        FormulaLimits::secure_default()
    );
    assert_eq!(
        untrusted.default_traversal_limits(),
        TraversalLimits::default()
    );
    // Formulas just inside the untrusted defaults still evaluate.
    assert_eq!(
        untrusted
            .evaluate_formula("Sheet1", &binary_chain(512))
            .unwrap(),
        CellValue::Number(513.0)
    );
    // The formula itself is the first nesting level.
    assert_eq!(
        untrusted.evaluate_formula("Sheet1", &nesting(63)).unwrap(),
        CellValue::Number(1.0)
    );
    let (_, limit, _, _) = limit_error(
        untrusted
            .evaluate_formula("Sheet1", &nesting(64))
            .unwrap_err(),
    );
    assert_eq!(limit, 64);
    // Explicit limits above the untrusted ceilings are rejected.
    let above_ceiling = TraversalLimits::new_for(
        Trust::Trusted,
        DEFAULT_MAX_ROWS,
        DEFAULT_MAX_COLUMNS,
        200_000_000,
        DEFAULT_MAX_OUTPUT_BYTES,
    )
    .unwrap();
    assert!(untrusted
        .render_to_svg_with_limits(&render_options(), above_ceiling)
        .is_err());
    assert!(untrusted
        .get_cell_value_with_limits("Sheet1", "A1", above_ceiling)
        .is_err());
    assert!(Workbook::new()
        .render_to_svg_with_limits(&render_options(), above_ceiling)
        .is_ok());
    let above_formula_ceiling = FormulaLimits {
        per_formula_tokens: 65_537,
        ..FormulaLimits::secure_default()
    };
    assert!(untrusted
        .evaluate_formula_with_limits("Sheet1", "1+1", above_formula_ceiling)
        .is_err());
    assert_eq!(
        Workbook::new()
            .evaluate_formula_with_limits("Sheet1", "1+1", above_formula_ceiling)
            .unwrap(),
        CellValue::Number(2.0)
    );
}

#[test]
fn explicit_per_call_limits_override_trust() {
    let mut trusted = data_workbook(6);
    assert_eq!(trusted.trust(), Trust::Trusted);

    let (dimension, limit, hinted, text) = limit_error(
        trusted
            .render_to_svg_with_limits(&render_options(), cell_limits(5))
            .unwrap_err(),
    );
    assert_eq!(dimension, ResourceDimension::CellCount);
    assert_eq!(limit, 5);
    assert!(!hinted);
    assert!(!text.ends_with(HINT), "{text}");

    let (_, limit, hinted, _) = limit_error(
        trusted
            .add_pivot_table_with_limits(&pivot_config(), cell_limits(5))
            .unwrap_err(),
    );
    assert_eq!(limit, 5);
    assert!(!hinted);
    assert!(trusted.get_pivot_tables().is_empty());

    let explicit = FormulaLimits {
        per_formula_binary_chain_depth: 10,
        ..FormulaLimits::secure_default()
    };
    let (_, limit, hinted, _) = limit_error(
        trusted
            .evaluate_formula_with_limits("Sheet1", &binary_chain(11), explicit)
            .unwrap_err(),
    );
    assert_eq!(limit, 10);
    assert!(!hinted);

    // The workbook defaults still apply when no explicit limit is given.
    trusted.add_pivot_table(&pivot_config()).unwrap();
    trusted.render_to_svg(&render_options()).unwrap();
}

#[test]
fn csv_output_limit_is_explicit() {
    // 4,100 rows that each reach column 16,384 serialize to about 64.1 MiB
    // from a few kilobytes of input.
    let rows: Vec<(u32, Vec<(u32, CellValue)>)> = (1..=4_100)
        .map(|row| (row, vec![(16_384, CellValue::Number(1.0))]))
        .collect();
    let (dimension, limit, hinted, text) = limit_error(
        serialize_csv_with_policy(&rows, CsvFormulaPolicy::SpreadsheetSafe).unwrap_err(),
    );
    assert_eq!(dimension, ResourceDimension::OutputBytes);
    assert_eq!(limit, MAX_CSV_OUTPUT_BYTES);
    assert!(hinted);
    assert!(text.ends_with(HINT), "{text}");

    let csv = serialize_csv_with_limit(&rows, CsvFormulaPolicy::SpreadsheetSafe, u64::MAX).unwrap();
    assert_eq!(csv.len(), 4_100 * 16_384 + 4_099);
    assert!(u64::try_from(csv.len()).unwrap() > MAX_CSV_OUTPUT_BYTES);

    let small = &rows[..1];
    let (_, limit, hinted, _) = limit_error(
        serialize_csv_with_limit(small, CsvFormulaPolicy::SpreadsheetSafe, 16_383).unwrap_err(),
    );
    assert_eq!(limit, 16_383);
    assert!(!hinted);
    assert_eq!(
        serialize_csv_with_limit(small, CsvFormulaPolicy::SpreadsheetSafe, 16_384)
            .unwrap()
            .len(),
        16_384
    );
}
