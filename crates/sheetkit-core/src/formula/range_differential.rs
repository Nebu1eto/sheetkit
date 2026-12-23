//! Differential and accounting tests of range reads.
//!
//! Every test runs the same workbooks in each [`RangeReadMode`] and compares
//! results and errors with the dense reference bodies.

use crate::cell::CellValue;
use crate::error::Error;
use crate::formula::eval::{with_range_read_mode, RangeReadMode, CELL_VALUE_SLOT_BYTES};
use crate::formula::FormulaLimits;
use crate::workbook::Workbook;

const SHEET: &str = "Sheet1";

const MODES: [RangeReadMode; 5] = [
    RangeReadMode::Reference,
    RangeReadMode::Auto,
    RangeReadMode::Walk,
    RangeReadMode::List,
    RangeReadMode::SplitGaps,
];

/// Describes an error with its resource metadata, so that comparisons cover
/// dimension, limit, observed value and stage.
fn describe_error(error: &Error) -> String {
    match error.resource_metadata() {
        Some(metadata) => format!(
            "error: {error} [{} {} {} {:?}]",
            metadata.dimension_code(),
            metadata.limit(),
            metadata.observed(),
            metadata.stage_code()
        ),
        None => format!("error: {error}"),
    }
}

fn describe(result: &crate::error::Result<CellValue>) -> String {
    match result {
        Ok(value) => format!("{value:?}"),
        Err(error) => describe_error(error),
    }
}

fn evaluate(wb: &Workbook, formula: &str, limits: Option<FormulaLimits>) -> String {
    describe(&match limits {
        Some(limits) => wb.evaluate_formula_with_limits(SHEET, formula, limits),
        None => wb.evaluate_formula(SHEET, formula),
    })
}

/// Writes every formula into column Z, calculates, and describes the
/// cached results or the calculation error.
fn calculate(mut wb: Workbook, formulas: &[&str], limits: Option<FormulaLimits>) -> String {
    for (index, formula) in formulas.iter().enumerate() {
        wb.set_cell_formula(SHEET, &format!("Z{}", index + 1), formula)
            .unwrap();
    }
    let calculated = match limits {
        Some(limits) => wb.calculate_all_with_limits(limits),
        None => wb.calculate_all(),
    };
    if let Err(error) = calculated {
        return describe_error(&error);
    }
    (1..=formulas.len())
        .map(|row| {
            format!(
                "{:?}",
                wb.get_cell_value(SHEET, &format!("Z{row}")).unwrap()
            )
        })
        .collect::<Vec<_>>()
        .join("\n")
}

/// Asserts every pinned outcome in every mode through `evaluate_formula`,
/// and equal `calculate_all` results in every mode.
fn check_pins(build: fn() -> Workbook, limits: Option<FormulaLimits>, pins: &[(&str, &str)]) {
    let mut failures = Vec::new();
    for mode in MODES {
        with_range_read_mode(mode, || {
            let wb = build();
            for (formula, expected) in pins {
                let actual = evaluate(&wb, formula, limits);
                if actual != *expected {
                    failures.push(format!("{mode:?}: (\"{formula}\", {actual:?}),"));
                }
            }
        });
    }
    assert!(
        failures.is_empty(),
        "pin mismatches:\n{}",
        failures.join("\n")
    );
    let formulas: Vec<&str> = pins.iter().map(|(formula, _)| *formula).collect();
    let reference = with_range_read_mode(RangeReadMode::Reference, || {
        calculate(build(), &formulas, limits)
    });
    for mode in MODES {
        let actual = with_range_read_mode(mode, || calculate(build(), &formulas, limits));
        assert_eq!(actual, reference, "calculate_all differs in {mode:?}");
    }
}

fn set(wb: &mut Workbook, cell: &str, value: impl Into<CellValue>) {
    wb.set_cell_value(SHEET, cell, value).unwrap();
}

fn rich(text: &[&str]) -> CellValue {
    CellValue::RichString(
        text.iter()
            .map(|part| crate::rich_text::RichTextRun {
                text: (*part).to_string(),
                font: None,
                size: None,
                bold: true,
                italic: false,
                color: None,
            })
            .collect(),
    )
}

/// Values with blanks of every kind; the pins below name their cells.
fn pin_workbook() -> Workbook {
    let mut wb = Workbook::new();
    let style = wb
        .add_style(&crate::style::Style {
            font: Some(crate::style::FontStyle {
                bold: true,
                ..Default::default()
            }),
            ..Default::default()
        })
        .unwrap();
    set(&mut wb, "A1", 1.0);
    wb.set_cell_style(SHEET, "A2", style).unwrap();
    wb.set_cell_formula(SHEET, "A3", "\"\"").unwrap();
    set(&mut wb, "A4", "a");
    set(&mut wb, "A6", 5.0);
    set(&mut wb, "A7", "A*");
    set(&mut wb, "A8", true);
    set(&mut wb, "A9", "");
    set(&mut wb, "A10", "b");
    set(&mut wb, "B1", "a");
    set(&mut wb, "B2", "x");
    set(&mut wb, "B4", "abc");
    set(&mut wb, "B5", 2.0);
    set(&mut wb, "B6", 3.0);
    set(&mut wb, "C1", 3.0);
    set(&mut wb, "C3", -1.0);
    for row in 1..=6 {
        set(&mut wb, &format!("E{row}"), f64::from(row));
    }
    set(&mut wb, "G3", 1.0);
    set(&mut wb, "G5", 3.0);
    set(&mut wb, "G6", "a");
    set(&mut wb, "G8", true);
    set(&mut wb, "I1", "h1");
    set(&mut wb, "H2", 1.0);
    set(&mut wb, "I2", "h2");
    set(&mut wb, "H4", 3.0);
    set(&mut wb, "I4", "h4");
    set(&mut wb, "H5", "b");
    set(&mut wb, "I5", "h5");
    set(&mut wb, "I6", "h6");
    set(&mut wb, "B20", 1.0);
    set(&mut wb, "D20", 3.0);
    set(&mut wb, "E20", "x");
    set(&mut wb, "A21", "r1");
    set(&mut wb, "B21", "r2");
    set(&mut wb, "D21", "r4");
    set(&mut wb, "E21", "r5");
    set(&mut wb, "K1", "1+i");
    set(&mut wb, "K3", "zz");
    set(&mut wb, "K4", "2");
    set(&mut wb, "M1", 45_293.0);
    set(&mut wb, "M3", 45_294.0);
    set(&mut wb, "N1", rich(&["a", "*"]));
    for row in 1..=3 {
        set(&mut wb, &format!("P{row}"), "aaaa");
    }
    wb
}

/// Error cells before and after two-cell cycles.
fn cycle_workbook() -> Workbook {
    let mut wb = Workbook::new();
    set(&mut wb, "J1", CellValue::Error("#N/A".to_string()));
    wb.set_cell_formula(SHEET, "J2", "J3").unwrap();
    wb.set_cell_formula(SHEET, "J3", "J2").unwrap();
    wb.set_cell_formula(SHEET, "J5", "J6").unwrap();
    wb.set_cell_formula(SHEET, "J6", "J5").unwrap();
    set(&mut wb, "J7", CellValue::Error("#DIV/0!".to_string()));
    set(&mut wb, "J8", 4.0);
    wb
}

#[test]
fn pin_r1_countblank_kinds_of_blank() {
    check_pins(
        pin_workbook,
        None,
        &[
            ("COUNTBLANK(A1:A5)", "Number(3.0)"),
            ("COUNTBLANK(A2)", "Number(1.0)"),
            ("COUNTBLANK(A3)", "Number(1.0)"),
            ("COUNTBLANK(A5)", "Number(1.0)"),
            ("COUNTBLANK(A9)", "Number(1.0)"),
            ("COUNTBLANK(A1:C10)", "Number(17.0)"),
        ],
    );
}

#[test]
fn pin_r2_countif_criteria_over_blanks() {
    check_pins(
        pin_workbook,
        None,
        &[
            ("COUNTIF(A1:A12,\"\")", "Number(6.0)"),
            ("COUNTIF(A1:A12,\"=\")", "Number(4.0)"),
            ("COUNTIF(A1:A12,\"<>\")", "Number(8.0)"),
            ("COUNTIF(A1:A12,\"*\")", "Number(5.0)"),
            ("COUNTIF(A1:A12,\"?*\")", "Number(3.0)"),
            ("COUNTIF(A1:A12,\"~*\")", "Number(0.0)"),
            ("COUNTIF(A1:A12,\"<b\")", "Number(4.0)"),
            ("COUNTIF(A1:A12,\">=a\")", "Number(3.0)"),
            ("COUNTIF(A1:A12,\"<>5\")", "Number(11.0)"),
            ("COUNTIF(A1:A12,\"5\")", "Number(1.0)"),
            ("COUNTIF(A1:A12,\">0\")", "Number(2.0)"),
            ("COUNTIF(A1:A12,\"<0\")", "Number(0.0)"),
            ("COUNTIF(A1:A12,\"a*\")", "Number(2.0)"),
            ("COUNTIF(A1:C12,\"\")", "Number(23.0)"),
            ("COUNTIF(A1:C12,\"<>\")", "Number(15.0)"),
            ("COUNTIF(A1:C12,\"*\")", "Number(8.0)"),
            ("COUNTIF(A1:C12,\"<>a*\")", "Number(32.0)"),
            ("COUNTIF(A1:A12,N1)", "Number(2.0)"),
            ("COUNTIF(A1:C12,N1)", "Number(4.0)"),
            ("COUNTIF(A5,\"\")", "Number(1.0)"),
            ("COUNTIF(A5,\"*\")", "Number(0.0)"),
        ],
    );
}

#[test]
fn pin_r3_sumif_and_averageif_with_other_shapes() {
    // The last range takes the shape of the first from its top-left cell.
    check_pins(
        pin_workbook,
        None,
        &[
            ("SUMIF(A1:C2,\"<>\",E1:E6)", "Number(1.0)"),
            ("SUMIF(E1:E6,\">2\",A1:C2)", "Number(5.0)"),
            ("SUMIF(A6:C6,\"<>\",E1:E3)", "Number(1.0)"),
            ("SUMIF(E1:E3,\">0\",A6:C6)", "Number(5.0)"),
            ("SUMIF(E1:E6,\">0\",C1:C2)", "Number(2.0)"),
            ("SUMIF(C1:C2,\"\",E1:E6)", "Number(2.0)"),
            ("SUMIF(A1:A12,\"\")", "Number(0.0)"),
            ("SUMIF(A1:A12,\"<>\")", "Number(6.0)"),
            ("SUMIF(A1:A12,\"*\",E1:E12)", "Number(7.0)"),
            ("AVERAGEIF(A1:C2,\"<>\",E1:E6)", "Number(1.0)"),
            ("AVERAGEIF(E1:E6,\">2\",A1:C2)", "Number(5.0)"),
            ("AVERAGEIF(C1:C2,\"\",E1:E6)", "Number(2.0)"),
            ("AVERAGEIF(A1:A12,\"\")", "Error(\"#DIV/0!\")"),
            ("AVERAGEIF(A1:A12,\"?*\",E1:E12)", "Number(4.0)"),
        ],
    );
}

#[test]
fn pin_r4_multi_criteria_lengths_and_early_exit() {
    check_pins(
        pin_workbook,
        None,
        &[
            (
                "SUMIFS(E1:E6,A1:A6,\"<>\",B1:B3,\"<>x\")",
                "Error(\"#VALUE!\")",
            ),
            ("SUMIFS(E1:E3,A1:A3,\"<>\",B1:B3,\"<>x\")", "Number(4.0)"),
            ("SUMIFS(E1:E6,B1:B6,\"*\",A1:A6,\">0\")", "Number(1.0)"),
            ("SUMIFS(E1:E6,A1:A3,\"\",C1:C6,\"\")", "Error(\"#VALUE!\")"),
            ("SUMIFS(E1:E3,A1:A3,\"\",C1:C3,\"\")", "Number(2.0)"),
            ("SUMIFS(E1:E6,B1:B6,\"x\",A1:A6,\"a*\")", "Number(0.0)"),
            ("SUMIFS(E1:E6,A1:A6,1,C1:H1,1)", "Error(\"#VALUE!\")"),
            ("SUMIFS(E1:E6,A1:A6,1,INDEX(C1:C6,0),1)", "Number(0.0)"),
            ("COUNTIFS(A1:A12,\"\",B1:B4,\"*\")", "Error(\"#VALUE!\")"),
            ("COUNTIFS(A1:A4,\"\",B1:B4,\"*\")", "Number(1.0)"),
            ("COUNTIFS(B1:B4,\"x\",A1:A12,\"a*\")", "Error(\"#VALUE!\")"),
            ("COUNTIFS(B1:B4,\"x\",A1:A4,\"a*\")", "Number(0.0)"),
            ("COUNTIFS(A1:A3,\"\",C1:C12,\"\")", "Error(\"#VALUE!\")"),
            ("COUNTIFS(A1:A3,\"\",C1:C3,\"\")", "Number(1.0)"),
            ("COUNTIFS(A1:A12,\"\",C1:C12,\"\")", "Number(5.0)"),
            ("COUNTIFS(A1:A12,\"<>1\",B1:B12,\"?*\")", "Number(2.0)"),
            (
                "AVERAGEIFS(E1:E6,A1:A6,\"\",C1:C3,\"\")",
                "Error(\"#VALUE!\")",
            ),
            ("AVERAGEIFS(E1:E3,A1:A3,\"\",C1:C3,\"\")", "Number(2.0)"),
            (
                "AVERAGEIFS(E1:E6,A1:A12,\"*\",C1:C3,\"<>\")",
                "Error(\"#VALUE!\")",
            ),
            ("AVERAGEIFS(E1:E3,A1:A3,\"*\",C1:C3,\"<>\")", "Number(3.0)"),
        ],
    );
}

#[test]
fn pin_r5_match_over_blank_runs() {
    let mut pins = Vec::new();
    for value in ["0", "\"\"", "-1", "\"a\"", "TRUE", "2"] {
        for match_type in ["0", "1", "-1"] {
            pins.push(format!("MATCH({value},G1:G9,{match_type})"));
        }
    }
    pins.push("MATCH(1,A1:B2,0)".to_string());
    pins.push("MATCH(0,G1:G2,1)".to_string());
    pins.push("MATCH(5,G1:G9)".to_string());
    let recorded = [
        "Error(\"#N/A\")",
        "Error(\"#N/A\")",
        "Number(5.0)",
        "Error(\"#N/A\")",
        "Error(\"#N/A\")",
        "Number(6.0)",
        "Error(\"#N/A\")",
        "Error(\"#N/A\")",
        "Number(5.0)",
        "Number(6.0)",
        "Number(6.0)",
        "Number(6.0)",
        "Number(8.0)",
        "Number(8.0)",
        "Number(8.0)",
        "Error(\"#N/A\")",
        "Number(3.0)",
        "Error(\"#N/A\")",
        "Error(\"#N/A\")",
        "Error(\"#N/A\")",
        "Number(5.0)",
    ];
    let pairs: Vec<(&str, &str)> = pins
        .iter()
        .map(String::as_str)
        .zip(recorded.iter().copied())
        .collect();
    assert_eq!(pairs.len(), pins.len());
    check_pins(pin_workbook, None, &pairs);
}

#[test]
fn pin_r6_vlookup_and_hlookup_over_blank_keys() {
    check_pins(
        pin_workbook,
        None,
        &[
            ("VLOOKUP(0,H1:I6,2,TRUE)", "Error(\"#N/A\")"),
            ("VLOOKUP(1,H1:I6,2,TRUE)", "String(\"h2\")"),
            ("VLOOKUP(2,H1:I6,2,TRUE)", "String(\"h2\")"),
            ("VLOOKUP(3,H1:I6,2,TRUE)", "String(\"h4\")"),
            ("VLOOKUP(\"b\",H1:I6,2,TRUE)", "String(\"h5\")"),
            ("VLOOKUP(-1,H1:I6,2,TRUE)", "Error(\"#N/A\")"),
            ("VLOOKUP(0,H1:I6,2,FALSE)", "Error(\"#N/A\")"),
            ("VLOOKUP(\"\",H1:I6,2,FALSE)", "Error(\"#N/A\")"),
            ("VLOOKUP(3,H1:I6,2,FALSE)", "String(\"h4\")"),
            ("VLOOKUP(2,H1:I6,2,FALSE)", "Error(\"#N/A\")"),
            ("VLOOKUP(1,H1:I6,1,TRUE)", "Number(1.0)"),
            ("VLOOKUP(1,H1:I6,3,TRUE)", "Error(\"#REF!\")"),
            ("VLOOKUP(0,H3:I3,2,TRUE)", "Error(\"#N/A\")"),
            ("HLOOKUP(0,A20:E21,2,TRUE)", "Error(\"#N/A\")"),
            ("HLOOKUP(1,A20:E21,2,TRUE)", "String(\"r2\")"),
            ("HLOOKUP(2,A20:E21,2,TRUE)", "String(\"r2\")"),
            ("HLOOKUP(3,A20:E21,2)", "String(\"r4\")"),
            ("HLOOKUP(\"x\",A20:E21,2,FALSE)", "String(\"r5\")"),
            ("HLOOKUP(0,A20:E21,2,FALSE)", "Error(\"#N/A\")"),
            ("HLOOKUP(2,A20:E21,2,FALSE)", "Error(\"#N/A\")"),
            ("HLOOKUP(1,A20:E21,3)", "Error(\"#REF!\")"),
        ],
    );
}

#[test]
fn pin_r7_index_blank_and_bounds() {
    check_pins(
        pin_workbook,
        None,
        &[
            ("INDEX(H1:I6,1,1)", "Empty"),
            ("INDEX(H1:I6,4,2)", "String(\"h4\")"),
            ("INDEX(H1:I6,3,2)", "Empty"),
            ("INDEX(H1:I6,7,1)", "Error(\"#REF!\")"),
            ("INDEX(H1:I6,1,3)", "Error(\"#REF!\")"),
            ("INDEX(H1:I6,0,1)", "Empty"),
            ("INDEX(G1:G9,4)", "Empty"),
            ("INDEX(G1:G9,5)", "Number(3.0)"),
        ],
    );
}

#[test]
fn pin_r8_lookup_with_short_result_vector() {
    check_pins(
        pin_workbook,
        None,
        &[
            ("LOOKUP(3,G1:G9,E1:E3)", "Number(5.0)"),
            ("LOOKUP(3,G1:G9,E1)", "String(\"h1\")"),
            ("LOOKUP(3,G1:G9,XFD1)", "Number(0.0)"),
            ("LOOKUP(3,G1:G9,A1048575:A1048576)", "Number(0.0)"),
            ("LOOKUP(3,G1:G9,A20:B21)", "Error(\"#N/A\")"),
            ("LOOKUP(3,A20:E21)", "String(\"r4\")"),
            ("LOOKUP(3,G1:I9)", "String(\"h5\")"),
            ("LOOKUP(3,G1:G9,E1:E6)", "Number(5.0)"),
            ("LOOKUP(0,G1:G9)", "Error(\"#N/A\")"),
            ("LOOKUP(\"a\",G1:G9,H1:H9)", "Empty"),
            ("LOOKUP(-1,G1:G9,E1:E9)", "Error(\"#N/A\")"),
            ("LOOKUP(2,G3:H5,E1:E9)", "Number(1.0)"),
        ],
    );
}

#[test]
fn pin_r9_complex_sums_with_blank_and_invalid_values() {
    check_pins(
        pin_workbook,
        None,
        &[
            ("IMSUM(K1:K4)", "Error(\"#NUM!\")"),
            ("IMSUM(K1,K4)", "String(\"3+i\")"),
            ("IMSUM(K3:K4,K2)", "Error(\"#NUM!\")"),
            ("IMSUM(K1:K2)", "String(\"1+i\")"),
            ("IMSUM(K4,K1)", "String(\"3+i\")"),
            ("IMPRODUCT(K1:K2)", "String(\"0\")"),
            ("IMPRODUCT(K1,K4)", "String(\"2+2i\")"),
            ("IMPRODUCT(K2:K4)", "Error(\"#NUM!\")"),
            ("IMSUM(K2)", "String(\"0\")"),
        ],
    );
}

#[test]
fn pin_r10_logical_and_counta_over_blank_ranges() {
    check_pins(
        pin_workbook,
        None,
        &[
            ("AND(L1:L5)", "Error(\"#VALUE!\")"),
            ("OR(L1:L5)", "Error(\"#VALUE!\")"),
            ("XOR(L1:L5)", "Error(\"#VALUE!\")"),
            ("COUNTA(L1:L5)", "Number(0.0)"),
            ("AND(L1:L5,TRUE)", "Bool(true)"),
            ("OR(L1:L5,A8)", "Bool(true)"),
            ("XOR(A8,L1:L3,A8)", "Bool(false)"),
            ("COUNTA(A1:C12)", "Number(15.0)"),
            ("COUNTA(L1,L2:L3)", "Number(0.0)"),
            ("AND(A1:A3)", "Bool(true)"),
            ("OR(B1:B2)", "Error(\"#VALUE!\")"),
        ],
    );
}

#[test]
fn pin_r11_aggregate_error_and_cycle_order() {
    check_pins(
        cycle_workbook,
        None,
        &[
            ("SUM(J1:J3)", "error: circular reference detected at J2"),
            ("SUM(J5:J7)", "error: circular reference detected at J5"),
            ("MIN(J1:J3)", "error: circular reference detected at J2"),
            ("MAX(J5:J7)", "error: circular reference detected at J5"),
            ("MODE(J1:J3)", "error: circular reference detected at J2"),
            ("MEDIAN(J5:J7)", "error: circular reference detected at J5"),
            ("SUM(J7:J8)", "Error(\"#DIV/0!\")"),
            ("SUM(J1:J1)", "Error(\"#N/A\")"),
            ("COUNT(J1:J8)", "error: circular reference detected at J2"),
        ],
    );
}

#[test]
fn pin_r12_ranges_in_scalar_context() {
    check_pins(
        pin_workbook,
        None,
        &[
            ("A5:A7+1", "Number(1.0)"),
            ("ABS(C2:C4)", "Number(0.0)"),
            ("A1:A3+1", "Number(2.0)"),
            ("-C2:C3", "Number(0.0)"),
            ("ABS(B2:B4)", "Error(\"#VALUE!\")"),
            ("LEN(L1:L3)", "Number(0.0)"),
        ],
    );
}

const HOLIDAY_FORMULAS: [&str; 4] = [
    "NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,31),M1:M4)",
    "WORKDAY(DATE(2024,1,1),10,M1:M4)",
    "NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,31),M1:M1000)",
    "WORKDAY(DATE(2024,1,1),10,M1:M1000)",
];

fn check_holiday_pins(steps: Option<u64>, expected: [&str; 4]) {
    let limits = steps.map(|steps| FormulaLimits {
        operation_evaluation_steps: steps,
        ..FormulaLimits::secure_default()
    });
    let pins: Vec<(&str, &str)> = HOLIDAY_FORMULAS.into_iter().zip(expected).collect();
    check_pins(pin_workbook, limits, &pins);
}

#[test]
fn pin_r13_holidays_with_blanks() {
    check_holiday_pins(
        None,
        [
            "Number(21.0)",
            "Date(45308.0)",
            "Number(21.0)",
            "Date(45308.0)",
        ],
    );
}

#[test]
fn pin_r13_holidays_charge_their_area_at_1000_steps() {
    check_holiday_pins(
        Some(1_000),
        [
            "Number(21.0)",
            "Date(45308.0)",
            "error: resource limit exceeded: operation=formula_calculate category=formula dimension=operation_count limit=1000 observed=1009 stage=calculate [operation_count 1000 1009 Some(\"calculate\")]",
            "error: resource limit exceeded: operation=formula_calculate category=formula dimension=operation_count limit=1000 observed=1006 stage=calculate [operation_count 1000 1006 Some(\"calculate\")]",
        ],
    );
}

#[test]
fn pin_r13_holidays_charge_their_area_at_1009_steps() {
    check_holiday_pins(
        Some(1_009),
        [
            "Number(21.0)",
            "Date(45308.0)",
            "Number(21.0)",
            "Date(45308.0)",
        ],
    );
}

#[test]
fn pin_r13_holidays_charge_their_area_at_2000_steps() {
    check_holiday_pins(
        Some(2_000),
        [
            "Number(21.0)",
            "Date(45308.0)",
            "Number(21.0)",
            "Date(45308.0)",
        ],
    );
}

const READ_WINDOW_FORMULAS: [&str; 5] = [
    "SUM(P1:P3)",
    "COUNTA(P1:P3)",
    "COUNTIF(P1:P3,\"a*\")",
    "P1:P3",
    "INDEX(P1:P3,1)",
];

fn check_read_window_pins(extra: u64, expected: [&str; 5]) {
    let limits = FormulaLimits {
        per_formula_read_bytes: 3 * CELL_VALUE_SLOT_BYTES + extra,
        ..FormulaLimits::secure_default()
    };
    let pins: Vec<(&str, &str)> = READ_WINDOW_FORMULAS.into_iter().zip(expected).collect();
    check_pins(pin_workbook, Some(limits), &pins);
}

#[test]
fn pin_r14_read_window_exceeded_on_the_second_text() {
    check_read_window_pins(6, ["error: resource limit exceeded: operation=formula_calculate category=formula dimension=retained_bytes limit=102 observed=104 stage=calculate [retained_bytes 102 104 Some(\"calculate\")]"; 5]);
}

#[test]
fn pin_r14_read_window_exceeded_on_the_third_text() {
    check_read_window_pins(8, ["error: resource limit exceeded: operation=formula_calculate category=formula dimension=retained_bytes limit=104 observed=108 stage=calculate [retained_bytes 104 108 Some(\"calculate\")]"; 5]);
}

#[test]
fn pin_r14_read_window_holds_every_text() {
    check_read_window_pins(
        12,
        [
            "Number(0.0)",
            "Number(3.0)",
            "Number(3.0)",
            "String(\"aaaa\")",
            "String(\"aaaa\")",
        ],
    );
}

// -- Generated workbooks --

/// xorshift64; deterministic per seed.
struct Rng(u64);

impl Rng {
    fn new(seed: u64) -> Self {
        Self(seed.wrapping_mul(0x9e37_79b9_7f4a_7c15) | 1)
    }

    fn next(&mut self) -> u64 {
        self.0 ^= self.0 << 13;
        self.0 ^= self.0 >> 7;
        self.0 ^= self.0 << 17;
        self.0
    }

    fn below(&mut self, bound: u64) -> u64 {
        self.next() % bound.max(1)
    }

    fn range(&mut self, low: u32, high: u32) -> u32 {
        low + self.below(u64::from(high - low) + 1) as u32
    }

    fn chance(&mut self, numerator: u64, denominator: u64) -> bool {
        self.below(denominator) < numerator
    }

    fn pick<'a, T>(&mut self, items: &'a [T]) -> &'a T {
        &items[self.below(items.len() as u64) as usize]
    }
}

const SHEETS: [&str; 3] = ["Sheet1", "Sheet2", "Sheet3"];
const TEXTS: [&str; 14] = [
    "", "a", "A", "a*", "b", "abc", "x", "5", "1+i", "2", "key1", "Key1", "~", "*",
];
const CRITERIA: [&str; 23] = [
    "\"\"",
    "\"=\"",
    "\"<>\"",
    "\"*\"",
    "\"?*\"",
    "\"~*\"",
    "\"<b\"",
    "\">=a\"",
    "\"<>5\"",
    "\"5\"",
    "\">0\"",
    "\"<0\"",
    "\"a*\"",
    "\"*a*\"",
    "\"<>a*\"",
    "\"A\"",
    "1",
    "TRUE",
    "\"<>\"&\"\"",
    "\"=a\"",
    "\">=4/1/2023\"",
    "\"#N/A\"",
    "\"<>#N/A\"",
];

/// Column of the formulas placed by `calculate_case`, beyond every
/// generated range.
const RESULT_COLUMN: &str = "CZ";

enum CellSpec {
    Value(CellValue),
    Style,
    Formula(String),
}

struct Case {
    /// Columns and rows holding data, per sheet.
    shapes: Vec<(u32, u32)>,
    cells: Vec<(usize, u32, u32, CellSpec)>,
    formulas: Vec<String>,
    /// Sum of the areas of every range in `formulas`.
    range_area: u64,
}

fn column_name(col: u32) -> String {
    crate::utils::cell_ref::column_number_to_name(col).unwrap()
}

fn cell_name(col: u32, row: u32) -> String {
    format!("{}{row}", column_name(col))
}

fn generated_value(rng: &mut Rng) -> CellValue {
    match rng.below(12) {
        0..=3 => CellValue::Number(rng.below(25) as f64 - 5.0),
        4 => CellValue::Number((rng.below(2_000) as f64 - 1_000.0) / 8.0),
        5..=7 => CellValue::String((*rng.pick(&TEXTS)).to_string()),
        8 => CellValue::Bool(rng.chance(1, 2)),
        9 => CellValue::Error((*rng.pick(&["#N/A", "#DIV/0!", "#VALUE!"])).to_string()),
        10 => rich(if rng.chance(1, 2) {
            &["a", "*"]
        } else {
            &["B"]
        }),
        _ => CellValue::Date(45_000.0 + rng.below(200) as f64),
    }
}

impl Case {
    fn generate(seed: u64) -> Self {
        let mut rng = Rng::new(seed);
        let sheet_count = rng.range(1, 3) as usize;
        let mut shapes = Vec::new();
        for _ in 0..sheet_count {
            // Most sheets are small; some reach the 60 x 300 maximum.
            let shape = if rng.chance(1, 12) {
                (rng.range(1, 60), rng.range(1, 300))
            } else {
                (rng.range(1, 10), rng.range(1, 30))
            };
            shapes.push(shape);
        }
        let mut case = Self {
            shapes,
            cells: Vec::new(),
            formulas: Vec::new(),
            range_area: 0,
        };
        for sheet in 0..sheet_count {
            let (cols, rows) = case.shapes[sheet];
            let density = *rng.pick(&[0, 5, 30, 70, 100]);
            for row in 1..=rows {
                for col in 1..=cols {
                    if !rng.chance(density, 100) {
                        continue;
                    }
                    let spec = if rng.chance(1, 25) {
                        CellSpec::Style
                    } else {
                        CellSpec::Value(generated_value(&mut rng))
                    };
                    case.cells.push((sheet, col, row, spec));
                }
            }
            // A few formula cells, which ranges then read; they may form
            // cycles.
            for _ in 0..rng.below(4) {
                let col = rng.range(1, cols + 2);
                let row = rng.range(1, rows + 3);
                let formula = case.cell_formula(&mut rng, sheet);
                case.cells
                    .push((sheet, col, row, CellSpec::Formula(formula)));
            }
        }
        let mut area = 0;
        for _ in 0..50 {
            let formula = case.formula(&mut rng, &mut area);
            case.formulas.push(formula);
        }
        case.range_area = area;
        case
    }

    /// A random range on `sheet` or another sheet, at most 18,000 cells,
    /// partly beyond the data; adds its area to `area`.
    fn range(&self, rng: &mut Rng, sheet: usize, area: &mut u64) -> String {
        let target = if rng.chance(1, 5) {
            rng.below(self.shapes.len() as u64) as usize
        } else {
            sheet
        };
        let (cols, rows) = self.shapes[target];
        let (max_col, max_row) = (cols + 5, rows + 10);
        let (mut c1, mut c2, mut r1, mut r2) = match rng.below(5) {
            0 => {
                let c = rng.range(1, max_col);
                (c, c, rng.range(1, max_row), rng.range(1, max_row))
            }
            1 => {
                let r = rng.range(1, max_row);
                (rng.range(1, max_col), rng.range(1, max_col), r, r)
            }
            2 => {
                let (c, r) = (rng.range(1, max_col), rng.range(1, max_row));
                (c, c, r, r)
            }
            _ => (
                rng.range(1, max_col),
                rng.range(1, max_col),
                rng.range(1, max_row),
                rng.range(1, max_row),
            ),
        };
        let width = u64::from(c1.max(c2) - c1.min(c2) + 1);
        while width * u64::from(r1.max(r2) - r1.min(r2) + 1) > 18_000 {
            r2 = (r1 + r2) / 2;
        }
        if rng.chance(1, 4) {
            std::mem::swap(&mut c1, &mut c2);
            std::mem::swap(&mut r1, &mut r2);
        }
        *area += width * u64::from(r1.max(r2) - r1.min(r2) + 1);
        let prefix = if target == sheet && rng.chance(4, 5) {
            String::new()
        } else {
            format!("{}!", SHEETS[target])
        };
        format!("{prefix}{}:{}", cell_name(c1, r1), cell_name(c2, r2))
    }

    fn cell_ref(&self, rng: &mut Rng, sheet: usize) -> String {
        let (cols, rows) = self.shapes[sheet];
        cell_name(rng.range(1, cols + 2), rng.range(1, rows + 3))
    }

    fn criterion(&self, rng: &mut Rng, sheet: usize) -> String {
        if rng.chance(1, 8) {
            self.cell_ref(rng, sheet)
        } else {
            (*rng.pick(&CRITERIA)).to_string()
        }
    }

    fn scalar(&self, rng: &mut Rng, sheet: usize) -> String {
        match rng.below(6) {
            0 => format!("\"{}\"", rng.pick(&TEXTS)),
            1 => "TRUE".to_string(),
            2 => self.cell_ref(rng, sheet),
            _ => format!("{}", rng.below(25) as i64 - 5),
        }
    }

    fn cell_formula(&self, rng: &mut Rng, sheet: usize) -> String {
        let mut area = 0;
        match rng.below(6) {
            0 => format!("{}+1", self.cell_ref(rng, sheet)),
            1 => format!("SUM({})", self.range(rng, sheet, &mut area)),
            2 => self.cell_ref(rng, sheet),
            3 => format!("COUNTIF({},\"a*\")", self.range(rng, sheet, &mut area)),
            4 => "\"\"".to_string(),
            _ => format!("IFERROR({}*2,0)", self.cell_ref(rng, sheet)),
        }
    }

    fn formula(&self, rng: &mut Rng, area: &mut u64) -> String {
        let sheet = 0;
        let inner = self.inner_formula(rng, sheet, area);
        match rng.below(8) {
            0 => format!("IFERROR({inner},-1)"),
            1 => {
                let other = self.inner_formula(rng, sheet, area);
                format!("IFERROR({inner},0)+IFERROR({other},0)")
            }
            _ => inner,
        }
    }

    fn inner_formula(&self, rng: &mut Rng, sheet: usize, area: &mut u64) -> String {
        let mut r = self.range(rng, sheet, area);
        if rng.chance(1, 10) {
            r = format!("INDEX({r},{},{})", rng.below(4), rng.below(3));
        }
        let k = rng.range(1, 4);
        match rng.below(40) {
            0 => format!("SUM({r})"),
            1 => format!("AVERAGE({r})"),
            2 => format!("MIN({r},{})", self.scalar(rng, sheet)),
            3 => format!("MAX({r})"),
            4 => format!("PRODUCT({r})"),
            5 => format!("MEDIAN({r})"),
            6 => format!("MODE({r})"),
            7 => format!("NPV(0.1,{r})"),
            8 => format!("COUNT({r},1,\"x\")"),
            9 => format!("COUNTA({r},{})", self.range(rng, sheet, area)),
            10 => format!("COUNTBLANK({r})"),
            11 => format!("AND({r})"),
            12 => format!("OR({r},FALSE)"),
            13 => format!("XOR({r},{})", self.range(rng, sheet, area)),
            14 => format!("IMSUM({r})"),
            15 => format!("IMPRODUCT({r},\"1+i\")"),
            16 => format!("LARGE({r},{k})"),
            17 => format!("SMALL({r},{k})"),
            18 => format!("RANK({},{r},{})", rng.below(10), rng.below(2)),
            19 => format!("SUMIF({r},{})", self.criterion(rng, sheet)),
            20 => format!(
                "SUMIF({r},{},{})",
                self.criterion(rng, sheet),
                self.range(rng, sheet, area)
            ),
            21 => format!(
                "AVERAGEIF({r},{},{})",
                self.criterion(rng, sheet),
                self.range(rng, sheet, area)
            ),
            22 | 23 => format!("COUNTIF({r},{})", self.criterion(rng, sheet)),
            24 => format!(
                "SUMIFS({r},{},{},{},{})",
                self.range(rng, sheet, area),
                self.criterion(rng, sheet),
                self.range(rng, sheet, area),
                self.criterion(rng, sheet)
            ),
            25 => format!(
                "AVERAGEIFS({r},{},{})",
                self.range(rng, sheet, area),
                self.criterion(rng, sheet)
            ),
            26 => format!(
                "COUNTIFS({r},{},{},{})",
                self.criterion(rng, sheet),
                self.range(rng, sheet, area),
                self.criterion(rng, sheet)
            ),
            27 => format!(
                "VLOOKUP({},{r},{k},{})",
                self.scalar(rng, sheet),
                rng.pick(&["TRUE", "FALSE"])
            ),
            28 => format!(
                "HLOOKUP({},{r},{k},{})",
                self.scalar(rng, sheet),
                rng.pick(&["TRUE", "FALSE"])
            ),
            29 => format!("INDEX({r},{},{})", rng.below(6), rng.below(4)),
            30 => format!("INDEX({r},{k})"),
            31 => format!(
                "MATCH({},{r},{})",
                self.scalar(rng, sheet),
                rng.pick(&["0", "1", "-1"])
            ),
            32 => format!("LOOKUP({},{r})", self.scalar(rng, sheet)),
            33 => format!(
                "LOOKUP({},{r},{})",
                self.scalar(rng, sheet),
                self.range(rng, sheet, area)
            ),
            34 => format!("NETWORKDAYS(45000,45100,{r})"),
            35 => format!("WORKDAY(45000,20,{r})"),
            36 => format!("{r}+1"),
            37 => format!("ABS({r})"),
            38 => format!("LEN({r})&ROWS({r})&COLUMNS({r})"),
            _ => format!(
                "SUM({r})+COUNTIF({},{})",
                self.range(rng, sheet, area),
                self.criterion(rng, sheet)
            ),
        }
    }

    fn build(&self) -> Workbook {
        let mut wb = Workbook::new();
        for name in &SHEETS[1..self.shapes.len()] {
            wb.new_sheet(name).unwrap();
        }
        let style = wb
            .add_style(&crate::style::Style {
                font: Some(crate::style::FontStyle {
                    italic: true,
                    ..Default::default()
                }),
                ..Default::default()
            })
            .unwrap();
        for (sheet, col, row, spec) in &self.cells {
            let (sheet, cell) = (SHEETS[*sheet], cell_name(*col, *row));
            match spec {
                CellSpec::Value(value) => wb.set_cell_value(sheet, &cell, value.clone()).unwrap(),
                CellSpec::Style => wb.set_cell_style(sheet, &cell, style).unwrap(),
                CellSpec::Formula(formula) => wb.set_cell_formula(sheet, &cell, formula).unwrap(),
            }
        }
        wb
    }

    /// Describes `evaluate_formula` for every formula, then `calculate_all`
    /// with every formula placed in `RESULT_COLUMN` and every cached result.
    fn outcomes(&self, limits: Option<FormulaLimits>) -> Vec<String> {
        let mut wb = self.build();
        let mut out: Vec<String> = self
            .formulas
            .iter()
            .map(|formula| format!("{formula} => {}", evaluate(&wb, formula, limits)))
            .collect();
        for (index, formula) in self.formulas.iter().enumerate() {
            wb.set_cell_formula(SHEET, &format!("{RESULT_COLUMN}{}", index + 1), formula)
                .unwrap();
        }
        let calculated = match limits {
            Some(limits) => wb.calculate_all_with_limits(limits),
            None => wb.calculate_all(),
        };
        match calculated {
            Err(error) => out.push(format!("calculate_all => {}", describe_error(&error))),
            Ok(()) => {
                for (sheet, col, row, spec) in &self.cells {
                    if matches!(spec, CellSpec::Formula(_)) {
                        let cell = cell_name(*col, *row);
                        let value = wb.get_cell_value(SHEETS[*sheet], &cell).unwrap();
                        out.push(format!("{}!{cell} => {value:?}", SHEETS[*sheet]));
                    }
                }
                for index in 1..=self.formulas.len() {
                    let cell = format!("{RESULT_COLUMN}{index}");
                    out.push(format!(
                        "{cell} => {:?}",
                        wb.get_cell_value(SHEET, &cell).unwrap()
                    ));
                }
            }
        }
        out
    }
}

fn case_count() -> u64 {
    std::env::var("SHEETKIT_DIFF_CASES")
        .ok()
        .and_then(|value| value.parse().ok())
        .unwrap_or(200)
}

/// Runs `case` in every mode under `limits` and panics with the seed and
/// the first difference from the reference.
fn assert_modes_agree(seed: u64, case: &Case, limits: Option<FormulaLimits>, label: &str) {
    let reference = with_range_read_mode(RangeReadMode::Reference, || case.outcomes(limits));
    for mode in &MODES[1..] {
        let actual = with_range_read_mode(*mode, || case.outcomes(limits));
        if actual != reference {
            let line = actual
                .iter()
                .zip(&reference)
                .position(|(a, b)| a != b)
                .unwrap_or(actual.len().min(reference.len()));
            panic!(
                "seed {seed} ({label}) differs in {mode:?} at line {line}:\n  actual:    {:?}\n  reference: {:?}",
                actual.get(line),
                reference.get(line)
            );
        }
    }
}

#[test]
fn ranges_match_reference_on_generated_workbooks() {
    let cases = case_count();
    for seed in 0..cases {
        let case = Case::generate(seed);
        assert_modes_agree(seed, &case, None, "trusted");
    }
    eprintln!("ranges_match_reference_on_generated_workbooks: {cases} cases in 5 modes");
}

#[test]
fn ranges_match_reference_under_limits() {
    let cases = case_count();
    for seed in 0..cases {
        let case = Case::generate(seed);
        let mut rng = Rng::new(seed ^ 0x5555_aaaa_5555_aaaa);
        let secure = FormulaLimits::secure_default();
        let need = case.range_area.max(1);
        let fractions = FormulaLimits {
            operation_range_cells: rng.below(need + 1),
            per_formula_read_bytes: rng.below(need / 4 + 1) * CELL_VALUE_SLOT_BYTES + rng.below(64),
            ..secure
        };
        let match_work = FormulaLimits {
            operation_match_work: rng.below(4_000),
            ..secure
        };
        assert_modes_agree(seed, &case, Some(secure), "secure default");
        assert_modes_agree(seed, &case, Some(fractions), "range fractions");
        assert_modes_agree(seed, &case, Some(match_work), "small match work");
    }
    eprintln!(
        "ranges_match_reference_under_limits: {cases} cases, 3 limit sets plus trusted, in 5 modes"
    );
}
