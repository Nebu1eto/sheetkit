//! Numeric results of formulas that depend on decimal, not binary, rounding.

use sheetkit_core::cell::CellValue;
use sheetkit_core::workbook::Workbook;

const SHEET: &str = "Sheet1";

/// An empty workbook opened as untrusted, so it has the default limits.
fn untrusted_workbook() -> Workbook {
    let bytes = Workbook::new().save_to_buffer().unwrap();
    Workbook::open_from_buffer(&bytes).unwrap()
}

fn eval(formula: &str) -> CellValue {
    Workbook::new().evaluate_formula(SHEET, formula).unwrap()
}

fn number(formula: &str) -> f64 {
    match eval(formula) {
        CellValue::Number(value) => value,
        other => panic!("{formula} should be a number, got {other:?}"),
    }
}

/// Assert that every formula gives exactly the `f64` nearest the decimal.
fn assert_exact(cases: &[(&str, f64)]) {
    for (formula, expected) in cases {
        assert_eq!(number(formula), *expected, "{formula}");
    }
}

#[test]
fn round_functions_ignore_binary_noise() {
    assert_exact(&[
        ("ROUND(1.005,2)", 1.01),
        ("ROUND(-1.005,2)", -1.01),
        ("ROUND(8.325,2)", 8.33),
        ("ROUNDUP(1.1,2)", 1.1),
        ("ROUNDUP(-1.1,2)", -1.1),
        ("ROUNDDOWN(4.35,2)", 4.35),
        ("ROUNDDOWN(1.15,2)", 1.15),
        ("ROUNDDOWN(-4.35,2)", -4.35),
        ("ROUNDUP(0.1+0.2,1)", 0.3),
        // Fractions that are not noise still move.
        ("ROUND(1.0049,2)", 1.0),
        ("ROUND(2.5,0)", 3.0),
        ("ROUND(-2.5,0)", -3.0),
        ("ROUND(1250,-2)", 1300.0),
        ("ROUND(123456789012.625,2)", 123_456_789_012.63),
        ("ROUNDUP(1.101,2)", 1.11),
        ("ROUNDUP(1201,-2)", 1300.0),
        ("ROUNDDOWN(4.359,2)", 4.35),
        ("ROUNDDOWN(-1299,-2)", -1200.0),
    ]);
}

#[test]
fn floor_and_ceiling_snap_the_quotient() {
    // Excel leaves the noise of the product: FLOOR(0.3,0.1) is 0.30000000000000004.
    assert_exact(&[
        ("FLOOR(0.3,0.1)", 3.0 * 0.1),
        ("FLOOR(4.35,0.01)", 435.0 * 0.01),
        ("FLOOR(-0.3,-0.1)", 3.0 * -0.1),
        ("FLOOR(0.29,0.1)", 2.0 * 0.1),
        ("CEILING(1.1,0.01)", 110.0 * 0.01),
        ("CEILING(0.1+0.2,0.1)", 3.0 * 0.1),
        ("CEILING(0.31,0.1)", 4.0 * 0.1),
        ("CEILING(-2.5,2)", -2.0),
    ]);
}

#[test]
fn logarithms_of_exact_powers_are_integers() {
    assert_exact(&[
        ("LOG(1000)", 3.0),
        ("LOG(1000,10)", 3.0),
        ("INT(LOG(1000))", 3.0),
        ("LOG(8,2)", 3.0),
        ("LOG(2^29,2)", 29.0),
        ("LOG(125,5)", 3.0),
        ("LOG(1/125,5)", -3.0),
        ("LOG(1,7)", 0.0),
    ]);
    let third = number("LOG(2,8)");
    assert!((third - 1.0 / 3.0).abs() < 1e-15, "got {third}");
}

#[test]
fn factorial_is_bounded_before_any_work_is_charged() {
    for workbook in [Workbook::new(), untrusted_workbook()] {
        for formula in ["FACT(1E300)", "FACT(1E9)", "FACT(171)", "FACT(-1)"] {
            assert_eq!(
                workbook.evaluate_formula(SHEET, formula).unwrap(),
                CellValue::Error("#NUM!".to_string()),
                "{formula}"
            );
        }
        // The fraction is dropped before the limit applies.
        for formula in ["FACT(170)", "FACT(170.9)"] {
            match workbook.evaluate_formula(SHEET, formula).unwrap() {
                CellValue::Number(value) => {
                    let relative = value / 7.257_415_615_307_994e306 - 1.0;
                    assert!(relative.abs() < 1e-13, "{formula} gave {value:e}");
                }
                other => panic!("{formula} should be a number, got {other:?}"),
            }
        }
    }
}

#[test]
fn error_function_reference_values() {
    // Abramowitz and Stegun, table 7.1, and its continuation to more digits.
    for (formula, expected) in [
        ("ERF(0)", 0.0),
        ("ERF(0.5)", 0.520_499_877_813_046_5),
        ("ERF(1)", 0.842_700_792_949_714_9),
        ("ERF(-1)", -0.842_700_792_949_714_9),
        ("ERF(2)", 0.995_322_265_018_952_7),
        ("ERF(3)", 0.999_977_909_503_001_4),
        ("ERF(1,2)", 0.152_621_472_069_237_8),
        ("ERFC(1)", 0.157_299_207_050_285_1),
        ("ERFC(-1)", 1.842_700_792_949_715),
        ("ERFC(2)", 0.004_677_734_981_047_266),
    ] {
        let value = number(formula);
        assert!(
            (value - expected).abs() < 1e-12,
            "{formula} gave {value}, expected {expected}"
        );
    }
    let tail = number("ERFC(10)");
    assert!(
        (tail / 2.088_487_583_762_545e-45 - 1.0).abs() < 1e-12,
        "ERFC(10) gave {tail:e}"
    );
}
