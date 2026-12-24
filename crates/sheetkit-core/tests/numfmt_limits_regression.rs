//! Regression tests for number-format length and scan-cost bounds.

mod support;

use std::panic::{catch_unwind, AssertUnwindSafe};

use sheetkit_core::cell::CellValue;
use sheetkit_core::numfmt::format_number;
use sheetkit_core::style::{NumFmtStyle, Style};
use sheetkit_core::workbook::Workbook;
use support::package::replaced_once;

/// Excel caps a custom format code at 255 characters; codes up to this many
/// bytes must still be interpreted.
const LONGEST_HONORED_CODE: usize = 4096;

fn format_without_panic(value: f64, code: &str) -> String {
    catch_unwind(AssertUnwindSafe(|| format_number(value, code)))
        .unwrap_or_else(|_| panic!("format_number panicked for a {}-byte code", code.len()))
}

/// Opens a workbook whose A1 holds `value` styled with `code`. The code is
/// written into the styles part, because `add_style` refuses one that Excel
/// cannot read.
fn reopened_workbook_with_format(value: f64, code: &str) -> Workbook {
    let mut wb = Workbook::new();
    let style = wb
        .add_style(&Style {
            num_fmt: Some(NumFmtStyle::Custom("0.0000".to_string())),
            ..Style::default()
        })
        .unwrap();
    wb.set_cell_value("Sheet1", "A1", value).unwrap();
    wb.set_cell_style("Sheet1", "A1", style).unwrap();
    let bytes = wb.save_to_buffer().unwrap();
    let attribute = |code: &str| format!("formatCode=\"{code}\"");
    let (from, to) = (attribute("0.0000"), attribute(code));
    let bytes = replaced_once(&bytes, "xl/styles.xml", &from, &to);
    Workbook::open_from_buffer(&bytes).unwrap()
}

// Widths and precisions derived from a format code must stay inside
// the range `std::fmt` accepts.

#[test]
fn over_long_precision_and_width_codes_fall_back_to_general() {
    let zeros = "0".repeat(70_000);
    let codes = [
        format!("0.{zeros}"),
        format!("ss.{zeros}"),
        format!("0E+{zeros}"),
        format!("0.{zeros}E+0"),
    ];
    for code in &codes {
        assert_eq!(
            format_without_panic(1.5, code),
            format_number(1.5, "General")
        );
    }
}

#[test]
fn code_at_the_length_bound_is_still_interpreted() {
    let code = format!("0.{}", "0".repeat(LONGEST_HONORED_CODE - 2));
    assert_eq!(code.len(), LONGEST_HONORED_CODE);
    let formatted = format_without_panic(1.5, &code);
    assert_eq!(formatted.len(), LONGEST_HONORED_CODE);

    let over = format!("{code}0");
    assert_eq!(format_without_panic(1.5, &over), "1.5");
}

#[test]
fn over_long_code_from_a_file_formats_as_general() {
    let code = format!("0.{}", "0".repeat(70_000));
    let wb = reopened_workbook_with_format(1.5, &code);
    let formatted = catch_unwind(AssertUnwindSafe(|| {
        wb.get_cell_formatted_value("Sheet1", "A1")
    }))
    .expect("get_cell_formatted_value panicked");
    assert_eq!(formatted.unwrap(), "1.5");
}

#[test]
fn text_function_with_concatenated_over_long_code_is_a_value_error() {
    let mut wb = Workbook::new();
    wb.set_cell_formula(
        "Sheet1",
        "A1",
        "TEXT(1.5,\"0.\"&REPT(\"0\",32000)&REPT(\"0\",32000)&REPT(\"0\",6000))",
    )
    .unwrap();
    catch_unwind(AssertUnwindSafe(|| wb.calculate_all()))
        .expect("calculate_all panicked")
        .unwrap();
    match wb.get_cell_value("Sheet1", "A1").unwrap() {
        CellValue::Formula {
            result: Some(result),
            ..
        } => assert_eq!(*result, CellValue::Error("#VALUE!".to_string())),
        other => panic!("expected a calculated formula, got {other:?}"),
    }
}

// A long run of commas must not trigger a quadratic scan through the
// public entry points.

#[test]
fn comma_heavy_code_from_a_file_formats_as_general() {
    let wb = reopened_workbook_with_format(2.0, &",".repeat(200_000));
    assert_eq!(wb.get_cell_formatted_value("Sheet1", "A1").unwrap(), "2");
}
