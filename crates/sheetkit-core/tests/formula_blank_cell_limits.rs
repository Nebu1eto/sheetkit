//! What a formula pays for the blank cells of large ranges: nothing that a caller
//! has to raise a limit for, but enough that hostile formulas end soon.

use std::time::{Duration, Instant};

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::formula::FormulaLimits;
use sheetkit_core::workbook::Workbook;

const SHEET: &str = "Sheet1";

/// A small list with a header in A1:H4 and a criterion in J1:J2.
fn workbook() -> Workbook {
    let mut workbook = Workbook::new();
    for (column, name) in ('A'..='H').enumerate() {
        let header = format!("Field{column}");
        workbook
            .set_cell_value(SHEET, &format!("{name}1"), header.as_str())
            .unwrap();
        for row in 2..=4 {
            let value = f64::from(row) + column as f64;
            workbook
                .set_cell_value(SHEET, &format!("{name}{row}"), value)
                .unwrap();
        }
    }
    workbook.set_cell_value(SHEET, "J1", "Field0").unwrap();
    workbook.set_cell_value(SHEET, "J2", ">2").unwrap();
    workbook
}

#[test]
fn ranges_over_many_whole_columns_calculate() {
    let mut workbook = workbook();
    for (formula, expected) in [
        ("SUM(A:H)", 156.0),
        ("COUNT(A:H)", 24.0),
        ("MAX(A:H)", 11.0),
        ("DSUM(A:H,\"Field1\",J1:J2)", 9.0),
        ("COUNTIF(A:H,\">9\")", 3.0),
        ("SUM(A:XFD)", 156.0),
    ] {
        let value = workbook.evaluate_formula(SHEET, formula).unwrap();
        assert_eq!(value, CellValue::Number(expected), "{formula}");
    }
    workbook.new_sheet("Sums").unwrap();
    workbook
        .set_cell_formula("Sums", "A1", "SUM(Sheet1!A:H)")
        .unwrap();
    workbook.calculate_all().unwrap();
    let CellValue::Formula { result, .. } = workbook.get_cell_value("Sums", "A1").unwrap() else {
        panic!("A1 holds no formula");
    };
    assert_eq!(result.as_deref(), Some(&CellValue::Number(156.0)));
}

/// Reads cost what they find, so that many of them over blank cells end soon.
#[test]
fn many_reads_of_whole_sheets_end_soon() {
    let mut workbook = workbook();
    let start = Instant::now();
    let formula = format!("SUM({})", vec!["A:XFD"; 200].join(","));
    let value = workbook.evaluate_formula(SHEET, &formula).unwrap();
    assert_eq!(value, CellValue::Number(200.0 * 156.0));

    workbook.new_sheet("Sums").unwrap();
    for row in 1..=10_000 {
        workbook
            .set_cell_formula("Sums", &format!("A{row}"), "SUM(Sheet1!A:XFD)")
            .unwrap();
    }
    workbook.calculate_all().unwrap();
    assert!(start.elapsed() < Duration::from_secs(60));
}

#[test]
fn limits_of_the_caller_count_used_cells() {
    let workbook = workbook();
    let limits = FormulaLimits {
        per_formula_read_bytes: 1_000,
        ..FormulaLimits::secure_default()
    };
    let result = workbook.evaluate_formula_with_limits(SHEET, "SUM(A:H)", limits);
    assert!(
        matches!(result, Err(Error::ResourceLimitExceeded(_))),
        "{result:?}"
    );
}

/// The names in the function tables, read from their source.
fn function_names() -> Vec<String> {
    let directory = concat!(env!("CARGO_MANIFEST_DIR"), "/src/formula/functions");
    let mut names = Vec::new();
    for entry in std::fs::read_dir(directory).unwrap() {
        let path = entry.unwrap().path();
        if path.extension().is_none_or(|extension| extension != "rs") {
            continue;
        }
        for line in std::fs::read_to_string(&path).unwrap().lines() {
            let arm = line.trim_start().strip_prefix('"');
            let Some((name, rest)) = arm.and_then(|arm| arm.split_once('"')) else {
                continue;
            };
            let is_name = name.starts_with(|c: char| c.is_ascii_uppercase())
                && name
                    .chars()
                    .all(|c| c.is_ascii_uppercase() || c.is_ascii_digit() || c == '.');
            if is_name && rest.trim_start().starts_with("=>") {
                names.push(name.to_string());
            }
        }
    }
    names.sort();
    names.dedup();
    names
}

/// Every function, given whole sheets for its arguments, has to end soon, with a
/// value or with an error.
#[test]
fn no_function_walks_the_blank_cells_of_whole_sheets() {
    let names = function_names();
    assert!(names.len() > 300, "{} names", names.len());
    let slow: Vec<String> = std::thread::scope(|scope| {
        let parts = names.chunks(names.len().div_ceil(4));
        let threads: Vec<_> = parts.map(|part| scope.spawn(|| slow_calls(part))).collect();
        let slow = threads.into_iter().map(|thread| thread.join().unwrap());
        slow.flatten().collect()
    });
    assert!(slow.is_empty(), "{slow:#?}");
}

/// The calls of the functions in `names` that take more than a few seconds.
///
/// Direct calls have to end without any limit. A call for each element of an
/// array is real work, which only the limits of files that are not trusted end.
fn slow_calls(names: &[String]) -> Vec<String> {
    let workbook = workbook();
    let mut slow = Vec::new();
    for name in names {
        let direct = [
            "A:XFD",
            "A:XFD,A:XFD",
            "1,A:XFD",
            "1,A:XFD,1",
            "A:XFD,\">1\",A:XFD",
            "A:XFD,1,A:XFD,A:XFD",
            "14,6,A:XFD,1",
        ];
        let spread = ["A:XFD", "A:XFD,1", "1,A:XFD,A:XFD,0"];
        let direct = direct.map(|arguments| (format!("{name}({arguments})"), None));
        let spread = spread.map(|arguments| {
            let formula = format!("SUMPRODUCT({name}({arguments}))");
            // A sixteenth of the default, as this test runs without optimization.
            let limits = FormulaLimits {
                operation_evaluation_steps: 1 << 22,
                ..FormulaLimits::secure_default()
            };
            (formula, Some(limits))
        });
        for (formula, limits) in direct.into_iter().chain(spread) {
            let start = Instant::now();
            let _ = match limits {
                Some(limits) => workbook.evaluate_formula_with_limits(SHEET, &formula, limits),
                None => workbook.evaluate_formula(SHEET, &formula),
            };
            let elapsed = start.elapsed();
            if elapsed > Duration::from_secs(30) {
                slow.push(format!("{formula}: {elapsed:?}"));
                eprintln!("{formula}: {elapsed:?}");
            }
        }
    }
    slow
}

/// Many reads of a filled sheet are real work, which ends at a limit.
#[test]
fn many_reads_of_a_filled_sheet_end_at_a_limit() {
    let mut workbook = Workbook::new();
    let row: Vec<CellValue> = (0..100).map(|n| CellValue::Number(f64::from(n))).collect();
    workbook
        .set_sheet_data(SHEET, vec![row; 1_000], 1, 1)
        .unwrap();
    workbook.new_sheet("Sums").unwrap();
    for row in 1..=10_000 {
        workbook
            .set_cell_formula("Sums", &format!("A{row}"), "SUM(Sheet1!A:XFD)")
            .unwrap();
    }
    // A 64th of the default, which 2,700 of these formulas reach.
    let limits = FormulaLimits {
        operation_range_cells: 1 << 22,
        ..FormulaLimits::secure_default()
    };
    let result = workbook.calculate_all_with_limits(limits);
    assert!(
        matches!(result, Err(Error::ResourceLimitExceeded(_))),
        "{result:?}"
    );
}

/// The array of a range without values has one row, but its rows are looked at.
#[test]
fn rows_without_a_value_count_in_arrays_of_ranges() {
    let mut workbook = Workbook::new();
    let row = vec![CellValue::Empty, CellValue::Number(1.0)];
    workbook
        .set_sheet_data(SHEET, vec![row; 60_000], 1, 1)
        .unwrap();
    let limits = FormulaLimits {
        operation_range_cells: 1 << 22,
        ..FormulaLimits::secure_default()
    };
    for range in ["A1:A60000", "A:A"] {
        let once = format!("SUMPRODUCT({range}*1)");
        let value = workbook.evaluate_formula_with_limits(SHEET, &once, limits);
        assert_eq!(value.unwrap(), CellValue::Number(0.0), "{range}");
        let formula = format!("SUM(_xlfn.MAP({{1,2,3}},_xlfn.LAMBDA(_xlpm.x,{once})))");
        let value = workbook.evaluate_formula_with_limits(SHEET, &formula, limits);
        assert_eq!(value.unwrap(), CellValue::Number(0.0), "{range}");
        let formula = formula.replace("{1,2,3}", "_xlfn.SEQUENCE(120)");
        let value = workbook.evaluate_formula_with_limits(SHEET, &formula, limits);
        assert!(
            matches!(value, Err(Error::ResourceLimitExceeded(_))),
            "{range}: {value:?}"
        );
    }
}

/// Formulas over whole columns are common, so that the default limits of an opened
/// file have to allow thousands of them.
#[test]
fn whole_columns_fit_the_default_limits() {
    let mut workbook = Workbook::new();
    let row: Vec<CellValue> = (0..4).map(|n| CellValue::Number(f64::from(n))).collect();
    workbook
        .set_sheet_data(SHEET, vec![row; 1_000], 1, 1)
        .unwrap();
    workbook.new_sheet("Formulas").unwrap();
    for row in 1..=1_000 {
        for (column, formula) in [
            ("A", "VLOOKUP(0,Sheet1!A:D,2,FALSE)"),
            ("B", "SUMIF(Sheet1!B:B,1,Sheet1!C:C)"),
            ("C", "SUM(Sheet1!D:D)"),
            ("D", "COUNTIFS(Sheet1!A:A,0,Sheet1!B:B,1)"),
        ] {
            workbook
                .set_cell_formula("Formulas", &format!("{column}{row}"), formula)
                .unwrap();
        }
    }
    let mut workbook = Workbook::open_from_buffer(&workbook.save_to_buffer().unwrap()).unwrap();
    for range in ["A:H", "A:Z", "A:XFD"] {
        let value = workbook.evaluate_formula(SHEET, &format!("SUM({range})"));
        assert_eq!(value.unwrap(), CellValue::Number(6_000.0), "{range}");
    }
    workbook.calculate_all().unwrap();
    for (cell, expected) in [
        ("A1000", 1.0),
        ("B1000", 2.0 * 1e3),
        ("C1000", 3.0 * 1e3),
        ("D1000", 1e3),
    ] {
        let CellValue::Formula { result, .. } = workbook.get_cell_value("Formulas", cell).unwrap()
        else {
            panic!("{cell} holds no formula");
        };
        assert_eq!(
            result.as_deref(),
            Some(&CellValue::Number(expected)),
            "{cell}"
        );
    }
}
