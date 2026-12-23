//! INDIRECT and OFFSET against results that were measured in Excel, and the order
//! of the calculation around them.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::formula::FormulaLimits;
use sheetkit_core::workbook::Workbook;
use support::excel::{fill, DataFile};

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "reference.tsv",
    text: include_str!("data/excel/reference.tsv"),
};

/// Formulas that SheetKit calculates as Excel does.
#[test]
fn results_match_excel() {
    EXCEL.check("cases", 1e-14);
}

/// Formulas that keep their stored results, with those of Excel: arrays of
/// references outside the functions that read each reference on its own, where Excel
/// gives results without a common rule, and `@` before a function.
#[test]
fn unknown_results_keep_the_stored_value() {
    EXCEL.check("kept", 1e-14);
}

fn formula(text: &str) -> CellValue {
    CellValue::Formula {
        expr: text.to_string(),
        result: None,
    }
}

/// A workbook with the formulas and numbers `cells` on Sheet1.
fn workbook(cells: &[(&str, &str)]) -> Workbook {
    let mut workbook = Workbook::new();
    fill(&mut workbook, "Sheet1", cells);
    workbook
}

fn result(workbook: &Workbook, cell: &str) -> CellValue {
    match workbook.get_cell_value("Sheet1", cell).unwrap() {
        CellValue::Formula { result, .. } => *result.unwrap(),
        value => value,
    }
}

fn is_cycle(cells: &[(&str, &str)]) -> bool {
    match workbook(cells).calculate_all() {
        Err(Error::CircularReference { .. }) => true,
        Err(error) => panic!("{error}"),
        Ok(()) => false,
    }
}

#[test]
fn cells_behind_a_reference_are_calculated_first() {
    let mut workbook = workbook(&[
        ("A1", "=INDIRECT(\"B\"&5)"),
        ("A2", "=SUM(OFFSET(B1,D1,0,2,1))"),
        ("A3", "=INDIRECT(\"R[2]C[1]\",FALSE)+A1"),
        ("A4", "=SUM(OFFSET(B1,4,0,2,1))"),
        ("B5", "=C5*2"),
        ("B6", "=INDIRECT(\"C\"&D2)"),
        ("C5", "=D1+3"),
        ("D1", "4"),
        ("D2", "=D1+1"),
    ]);
    for _ in 0..2 {
        workbook.calculate_all().unwrap();
        for (cell, value) in [("A1", 14.0), ("A2", 21.0), ("A3", 28.0), ("A4", 21.0)] {
            assert_eq!(result(&workbook, cell), CellValue::Number(value), "{cell}");
        }
    }
}

#[test]
fn only_cells_that_are_read_make_a_cycle() {
    assert!(is_cycle(&[("A1", "=INDIRECT(\"B1\")"), ("B1", "=A1+1")]));
    assert!(is_cycle(&[("A1", "=INDIRECT(\"A1\")")]));
    assert!(is_cycle(&[("A1", "=SUM(OFFSET(B1,0,-1,1,2))")]));
    assert!(is_cycle(&[("A1", "=OFFSET(A2,C1,0)"), ("C1", "-1")]));
    // The reference argument is not read, nor is the reference that ROWS counts.
    assert!(!is_cycle(&[
        ("B4", "=SUM(B1:OFFSET(B4,-1,0))"),
        ("B1", "2")
    ]));
    assert!(!is_cycle(&[
        ("A1", "=OFFSET(C1,D1,0)"),
        ("C1", "=A1+1"),
        ("D1", "1")
    ]));
    assert!(!is_cycle(&[(
        "A2",
        "=ROWS(OFFSET(A1,0,0,3,1))+ROW(INDIRECT(\"A2\"))"
    )]));
}

/// Each formula reads the one after it, so that the first one needs all.
#[test]
fn a_long_chain_does_not_exhaust_the_stack() {
    const LENGTH: u32 = 100_000;
    let mut workbook = Workbook::new();
    let cells = (1..LENGTH).map(|row| (row, "INDIRECT(\"A\"&(ROW()+1))+1"));
    for (row, text) in cells {
        let cell = format!("A{row}");
        workbook
            .set_cell_value("Sheet1", &cell, formula(text))
            .unwrap();
    }
    workbook
        .set_cell_value("Sheet1", &format!("A{LENGTH}"), 1.0)
        .unwrap();
    workbook.calculate_all().unwrap();
    assert_eq!(
        result(&workbook, "A1"),
        CellValue::Number(f64::from(LENGTH))
    );
}

#[test]
fn a_formula_that_is_not_calculated_gives_its_stored_result() {
    let mut workbook = workbook(&[("A1", "=INDIRECT(\"B1\")*2"), ("A2", "=OFFSET(B1,0,0)")]);
    let unknown = CellValue::Formula {
        expr: "NO.SUCH.FUNCTION(1)".to_string(),
        result: Some(Box::new(CellValue::Number(21.0))),
    };
    workbook.set_cell_value("Sheet1", "B1", unknown).unwrap();
    workbook.calculate_all().unwrap();
    assert_eq!(result(&workbook, "A1"), CellValue::Number(42.0));
    assert_eq!(result(&workbook, "A2"), CellValue::Number(21.0));
}

fn is_limited(workbook: &mut Workbook, limits: FormulaLimits) -> bool {
    match workbook.calculate_all_with_limits(limits) {
        Err(Error::ResourceLimitExceeded(_)) => true,
        Err(error) => panic!("{error}"),
        Ok(()) => false,
    }
}

#[test]
fn references_stay_within_the_limits() {
    let mut whole = workbook(&[
        ("A2", "=SUM(INDIRECT(\"Sheet1!C:XFD\"))"),
        ("A3", "=SUM(OFFSET(C1,0,0,1048576,16382))"),
        ("A4", "=OFFSET(C1,0,0,1E300,-1E300)"),
        ("D9", "5"),
    ]);
    whole.calculate_all().unwrap();
    assert_eq!(result(&whole, "A2"), CellValue::Number(5.0));
    assert_eq!(result(&whole, "A3"), CellValue::Number(5.0));
    assert_eq!(result(&whole, "A4"), CellValue::Error("#REF!".to_string()));

    // The order follows every formula that a fixed OFFSET names.
    let mut chained = Workbook::new();
    for row in 1..=200 {
        let cells = [
            (format!("A{row}"), "1+1"),
            (format!("B{row}"), "SUM(OFFSET(A1,0,0,200,1))"),
        ];
        for (cell, text) in cells {
            chained
                .set_cell_value("Sheet1", &cell, formula(text))
                .unwrap();
        }
    }
    let limits = chained.default_formula_limits();
    let edges = |operation_dependency_edges| FormulaLimits {
        operation_dependency_edges,
        ..limits
    };
    assert!(is_limited(&mut chained, edges(30_000)));
    assert!(!is_limited(&mut chained, edges(50_000)));

    // Text of INDIRECT and the references of an array are work.
    let steps = |operation_evaluation_steps| FormulaLimits {
        operation_evaluation_steps,
        ..limits
    };
    let mut long = workbook(&[("A1", "=INDIRECT(REPT(\"A\",30000))")]);
    assert!(is_limited(&mut long, steps(20_000)));
    assert!(!is_limited(&mut long, steps(100_000)));
}

/// Too many references keep the stored result and do not end the calculation.
#[test]
fn a_huge_array_of_references_is_not_calculated() {
    let mut workbook = workbook(&[("B1", "=1+1")]);
    let huge = CellValue::Formula {
        expr: "SUMPRODUCT(SUBTOTAL(9,OFFSET(D1,ROW(D1:D1000000)-1,0)))".to_string(),
        result: Some(Box::new(CellValue::Number(7.0))),
    };
    workbook.set_cell_value("Sheet1", "A1", huge).unwrap();
    workbook.calculate_all().unwrap();
    assert_eq!(result(&workbook, "A1"), CellValue::Number(7.0));
    assert_eq!(result(&workbook, "B1"), CellValue::Number(2.0));
}

#[test]
fn a_formula_without_a_cell_reads_references_too() {
    let workbook = EXCEL.section("cases").workbook();
    for (text, value) in [
        ("SUM(INDIRECT(\"Sales[Qty]\"))", 6.0),
        ("INDIRECT(\"'my sheet'!a2\")", 40.0),
        ("SUM(OFFSET(Three,0,1))", 60.0),
        (
            "SUMPRODUCT(SUMIF(INDIRECT({\"Jan\",\"Feb\"}&\"!A1:A2\"),\">5\"))",
            30.0,
        ),
    ] {
        let result = workbook.evaluate_formula("D", text).unwrap();
        assert_eq!(result, CellValue::Number(value), "{text}");
    }
}
