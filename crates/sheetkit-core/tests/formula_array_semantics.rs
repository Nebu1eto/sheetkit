//! Formulas that Excel calculates over arrays, calculated references, and
//! several sheets: those that SheetKit calculates, and those whose cached result
//! must survive `calculate_all`.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::formula::{evaluate, parse_formula, CellSnapshot, FormulaLimits};
use sheetkit_core::workbook::Workbook;
use support::package::{part_text, with_part};

const SHEET: &str = "Sheet1";
const SHEET_PART: &str = "xl/worksheets/sheet1.xml";

fn number(value: f64) -> CellValue {
    CellValue::Number(value)
}

fn error(code: &str) -> CellValue {
    CellValue::Error(code.to_string())
}

/// The sheets Sheet1, Data, Q1, and Q4. On Sheet1, A1:A9 is "y" except for
/// "x" in A2 and A5, and B1:B9 is 1 to 9; A1 of the other sheets is 50.
fn workbook() -> Workbook {
    let mut wb = Workbook::new();
    for sheet in ["Data", "Q1", "Q4"] {
        wb.new_sheet(sheet).unwrap();
        wb.set_cell_value(sheet, "A1", 50.0).unwrap();
    }
    for row in 1..=9_u32 {
        let key = if row == 2 || row == 5 { "x" } else { "y" };
        wb.set_cell_value(SHEET, &format!("A{row}"), key).unwrap();
        wb.set_cell_value(SHEET, &format!("B{row}"), f64::from(row))
            .unwrap();
    }
    wb
}

/// Stores `formula` with the cached value 777.
fn set_cached(wb: &mut Workbook, cell: &str, formula: &str) {
    let formula = CellValue::Formula {
        expr: formula.to_string(),
        result: Some(Box::new(number(777.0))),
    };
    wb.set_cell_value(SHEET, cell, formula).unwrap();
}

fn cached(wb: &Workbook, cell: &str) -> Option<CellValue> {
    match wb.get_cell_value(SHEET, cell).unwrap() {
        CellValue::Formula { result, .. } => result.map(|value| *value),
        value => panic!("{cell} should hold a formula, got {value:?}"),
    }
}

/// Checks what each formula, stored with the cached value 777 outside the
/// rows of the data, reads as before and after `calculate_all`.
fn check_cached(cases: &[(&str, CellValue)]) {
    let mut wb = workbook();
    let cells: Vec<_> = (0..cases.len()).map(|at| format!("D{}", at + 20)).collect();
    for (cell, (formula, _)) in cells.iter().zip(cases) {
        set_cached(&mut wb, cell, formula);
    }
    for (cell, (formula, expected)) in cells.iter().zip(cases) {
        let value = wb.evaluate_formula(SHEET, cell).unwrap();
        assert_eq!(&value, expected, "{formula} read by evaluate_formula");
    }
    wb.calculate_all().unwrap();
    for (cell, (formula, expected)) in cells.iter().zip(cases) {
        assert_eq!(cached(&wb, cell).as_ref(), Some(expected), "{formula}");
    }
}

#[test]
fn ordinary_formulas_with_arrays_are_calculated() {
    check_cached(&[
        ("LOOKUP(2,1/(A1:A9=\"x\"),B1:B9)", number(5.0)),
        ("lookup(2,1/(A1:A9=\"x\"),B1:B9)+1", number(6.0)),
        ("LOOKUP(9,B1:B9,B1:B9*2)", number(18.0)),
        ("SUMPRODUCT((A1:A9=\"x\")*B1:B9)", number(7.0)),
        ("IFERROR(SUMPRODUCT((A1:A9=\"x\")*B1:B9),0)", number(7.0)),
        // MATCH takes no array in an ordinary formula, but INDEX does.
        (
            "INDEX(B1:B9,MATCH(1,(A1:A9=\"x\")*(B1:B9>1),0))",
            error("#VALUE!"),
        ),
        (
            "INDEX(B1:B9,MATCH(1,INDEX((A1:A9=\"x\")*(B1:B9>1),0,1),0))",
            number(2.0),
        ),
        ("MAX(INDEX((A1:A9=\"x\")*B1:B9,0))", number(5.0)),
        ("MODE(B1:B9*0)", number(0.0)),
        ("ROUND(IRR(B1:B9-3),6)", number(0.413584)),
        ("ROWS(B1:B9*1)", number(9.0)),
        // A range that reaches the function around it through another node.
        ("VLOOKUP(\"x\",IF(TRUE,A1:B9,A1:B3),2,FALSE)", number(2.0)),
        ("SUM(IF(TRUE,B1:B9,B1:B3))", number(45.0)),
        ("SUM(1,CHOOSE(1,(B1:B9),B1:B3))", number(46.0)),
        ("SUM(SWITCH(1,1,B1:B9))", number(45.0)),
        ("SUM(_xlfn.IFS(TRUE,B1:B9))", number(45.0)),
        ("COUNTIF(IF(TRUE,B1:B9),\">1\")", number(8.0)),
        ("SUM((B1:B9))", number(45.0)),
        ("SUM(IF(TRUE,INDEX(A1:B9,0,2)))", number(45.0)),
    ]);
}

#[test]
fn formulas_whose_result_in_excel_is_not_known_keep_their_cached_values() {
    let formulas = [
        "SUMPRODUCT((Status=\"x\")*B1:B9)",
        "SUMPRODUCT(NOSUCH(B1:B9)*1)",
        "SUM(ISBLANK(IF({1;1},B1:B2))*1)",
        "SUM(ISODD(IF({1,1},3))*1)",
        "SUMPRODUCT(QUOTIENT(B1:B9,{1;2}))",
        "SUM(Sheet1!B1:B9 Data!A1:B9)",
        "SUM(COUNTIFS((A1:A2,A4:A5),\"x\"))",
    ];
    check_cached(&formulas.map(|formula| (formula, number(777.0))));
}

/// The rows after the last used one count as blank cells, without being held.
#[test]
fn whole_columns_are_calculated_as_arrays() {
    check_cached(&[
        ("SUMPRODUCT((A:A=\"x\")*B:B)", number(7.0)),
        ("SUMPRODUCT((A:A=\"\")*1)", number(1_048_576.0 - 9.0)),
        ("SUMPRODUCT(--(A:A<>\"x\"))", number(1_048_574.0)),
        ("LOOKUP(2,1/(A:A=\"x\"),B:B)", number(5.0)),
        ("MATCH(TRUE,INDEX(A:A=\"\",0),0)", number(10.0)),
        ("ROWS(A:A&\"\")", number(1_048_576.0)),
        ("INDEX(A:A&\"\",1048576)", CellValue::String(String::new())),
        ("SUMPRODUCT(ROW(A:A))", number(549_756_338_176.0)),
    ]);
}

/// A formula is calculated after every cell that it reads, also one that only
/// the calculation finds.
#[test]
fn calculated_references_are_read_in_order() {
    let mut wb = Workbook::new();
    let cells = [
        // Read through the shape of a calculated range: B1:B3.
        ("A1", "SUMIF(IF(TRUE,D1:D3),1,B1)"),
        ("A2", "SUM(B1:INDEX(B:B,3))"),
        ("A3", "SUM(IF(TRUE,B1):B3)"),
        ("A4", "SUM((B1:B2,B3))"),
        ("A5", "SUM(B1:B3 A3:C3)"),
        ("B1", "C1+1"),
        ("B2", "C2+1"),
        ("B3", "C3+1"),
        // Not a cycle, although the column holds the formula.
        ("B4", "SUM(B1:INDEX(B:B,ROW()-1))"),
        ("C1", "SUMPRODUCT({1,2}*D1)"),
        ("C2", "SUMPRODUCT({1,2}*D2)"),
        ("C3", "SUMPRODUCT({1,2}*D3)"),
    ];
    for (cell, formula) in cells {
        wb.set_cell_formula(SHEET, cell, formula).unwrap();
    }
    for cell in ["D1", "D2", "D3"] {
        wb.set_cell_value(SHEET, cell, 1.0).unwrap();
    }
    wb.calculate_all().unwrap();
    for (cell, expected) in [
        ("A1", 12.0),
        ("A2", 12.0),
        ("A3", 12.0),
        ("A4", 12.0),
        ("A5", 4.0),
        ("B4", 12.0),
    ] {
        assert_eq!(cached(&wb, cell), Some(number(expected)), "{cell}");
        let value = wb.evaluate_formula(SHEET, cell).unwrap();
        assert_eq!(value, number(expected), "{cell}");
    }

    wb.set_cell_formula(SHEET, "B3", "SUM(IF(TRUE,B1):B4)")
        .unwrap();
    assert!(matches!(
        wb.calculate_all(),
        Err(Error::CircularReference { .. })
    ));
}

#[test]
fn arrays_past_a_limit_fail_before_they_take_memory() {
    let mut wb = workbook();
    wb.set_cell_value(SHEET, "C1048576", 1.0).unwrap();
    for formula in [
        // More elements than one array may hold.
        "SUMPRODUCT(A:C*1)",
        "SUMPRODUCT(ROW(A:A)*{1,2,3})",
        "SUMPRODUCT(ROW(A:A)*COLUMN(1:1))",
        // More elements than one function may go through.
        "SUMPRODUCT(A1:XFD1048576*1)",
        // Areas that multiply.
        "SUM((B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9) \
         (B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9) \
         (B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9) \
         (B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9,B1:B9))",
    ] {
        let result = wb.evaluate_formula(SHEET, formula);
        assert!(
            matches!(result, Err(Error::ResourceLimitExceeded(_))),
            "{formula} gave {result:?}"
        );
    }
    // The blank rows of a whole column cost a sum of products nothing.
    let limits = FormulaLimits {
        operation_match_work: 2_000,
        ..FormulaLimits::secure_default()
    };
    let formula = "SUMPRODUCT((A:A=\"x\")*B:B)";
    let value = wb.evaluate_formula_with_limits(SHEET, formula, limits);
    assert_eq!(value.unwrap(), number(7.0));
    // The work on elements counts toward the limits of the calculation.
    let limits = FormulaLimits {
        operation_match_work: 1_000,
        ..FormulaLimits::secure_default()
    };
    let formula = "SUMPRODUCT((A1:A9=\"x\")*B1:B9)";
    assert!(wb
        .evaluate_formula_with_limits(SHEET, formula, limits)
        .is_ok());
    let formula = "SUMPRODUCT((A1:A99=\"x\")*B1:B99)";
    assert!(matches!(
        wb.evaluate_formula_with_limits(SHEET, formula, limits),
        Err(Error::ResourceLimitExceeded(_))
    ));
}

/// Nesting to the limit runs on the 2 MiB stack of a thread, also over a chain
/// of cells.
#[test]
fn nested_arrays_stay_within_the_stack() {
    let nested = |head: &str, tail: &str, depth: usize| {
        format!(
            "SUMPRODUCT({}{{1,2}}{})",
            head.repeat(depth),
            tail.repeat(depth)
        )
    };
    let run = move || {
        let mut wb = Workbook::new();
        for (formula, expected) in [
            (nested("ABS(", ")", 60), 3.0),
            (nested("(", ")", 60), 3.0),
            (nested("(1*", ")", 60), 3.0),
            (nested("-", "", 120), 3.0),
            (nested("(1*", ")", 120), 3.0),
            (nested("", "+0", 900), 3.0),
            (nested("IF(TRUE,", ")", 60), 3.0),
            (nested("CHOOSE(1,", ")", 120), 3.0),
            (nested("SWITCH(1,1,", ")", 120), 3.0),
            (nested("IFS(TRUE,", ")", 120), 3.0),
            (nested("INDEX(", ",0)", 120), 3.0),
            (nested("SUM(", ")", 120), 3.0),
            // Only the outermost call is the argument of SUMPRODUCT.
            (nested("IFERROR(", ",0)", 60), 1.0),
        ] {
            let value = wb.evaluate_formula(SHEET, &formula).unwrap();
            assert_eq!(value, number(expected), "{formula}");
        }
        wb.set_cell_value(SHEET, "A1", 1.0).unwrap();
        for row in 2..=500 {
            let formula = format!(
                "SUMPRODUCT({}A{}*{{1}}{})",
                "ABS(".repeat(40),
                row - 1,
                ")".repeat(40)
            );
            wb.set_cell_formula(SHEET, &format!("A{row}"), &formula)
                .unwrap();
        }
        assert_eq!(wb.evaluate_formula(SHEET, "A500").unwrap(), number(1.0));
    };
    std::thread::Builder::new()
        .stack_size(2 * 1024 * 1024)
        .spawn(run)
        .unwrap()
        .join()
        .unwrap();
}

#[test]
fn ordinary_formulas_with_ranges_are_still_calculated() {
    check_cached(&[
        ("LOOKUP(4.5,B1:B9,B1:B9)", number(4.0)),
        ("INDEX(B1:B9,MATCH(\"x\",A1:A9,0))", number(2.0)),
        ("SUM(INDEX(A1:B9,0,2))", number(45.0)),
        ("MODE(B1:B9,SUM(B1:B2),INDEX(B1:B9,9))", number(3.0)),
        ("IF(SUM(B1:B9)>1,MAX(B1:B9),0)", number(9.0)),
        ("SUM(IF(B1>0,B9,B1),COUNTIF(A1:A9,\"x\"))", number(11.0)),
        ("SUMIFS(B1:B9,A1:A9,\"x\",B1:B9,\">2\")", number(5.0)),
        ("ROWS(B1:B9)+ROW(B7)+COLUMNS(B1)", number(17.0)),
        ("MATCH(1,#REF!,0)", error("#REF!")),
        // One cell as the table of a lookup.
        ("MATCH(\"y\",A1,0)", number(1.0)),
        ("INDEX(B1,1)", number(1.0)),
        // Implicit intersection finds no cell in these rows.
        ("SUM(B1:B9*2)", error("#VALUE!")),
        ("ABS(B1:B9)", error("#VALUE!")),
        ("SUM(IFERROR(B1:B9,0))", number(0.0)),
        ("SUM(IF(B1:B9>0,1,0))", error("#VALUE!")),
    ]);
}

#[test]
fn array_formulas_in_one_cell_are_calculated() {
    let bytes = workbook().save_to_buffer().unwrap();
    let cases = [
        ("VLOOKUP(\"x\",A1:B9,2,FALSE)", 2.0),
        ("SUMIF(A1:A9,\"x\",B1:B9)", 7.0),
        ("SUM(B1:B9)", 45.0),
        ("SUM(ROW(B1:B9))", 45.0),
        ("SUM(INDEX(A1:B9,0,2))", 45.0),
        ("INDEX(B1:B9,0)", 1.0),
        ("SUM(COUNTIF(A1:A9,A1:A9))", 53.0),
        ("SUM(IF(B1:B9>1,B1:B9))", 44.0),
        ("LOOKUP(2,1/(A1:A9=\"x\"),B1:B9)", 5.0),
        ("MATCH(1,(A1:A9=\"x\")*(B1:B9>2),0)", 5.0),
        ("SUM(ISBLANK(IF({1;1},B1:B2))*1)", 777.0),
    ];
    let rows: String = (20..)
        .zip(&cases)
        .map(|(row, (formula, _))| {
            let formula = formula.replace('>', "&gt;");
            format!(
                "<row r=\"{row}\"><c r=\"D{row}\"><f t=\"array\" ref=\"D{row}\">{formula}</f>\
                 <v>777</v></c></row>"
            )
        })
        .collect();
    let xml = part_text(&bytes, SHEET_PART).replace("</sheetData>", &format!("{rows}</sheetData>"));
    let mut wb = Workbook::open_from_buffer(&with_part(&bytes, SHEET_PART, xml)).unwrap();
    wb.calculate_all().unwrap();
    for (row, (formula, expected)) in (20..).zip(&cases) {
        assert_eq!(
            cached(&wb, &format!("D{row}")),
            Some(number(*expected)),
            "{formula}"
        );
    }
}

/// The range of a dynamic array depends on its result, so an array calculation
/// does not take the place of its stored value.
#[test]
fn dynamic_arrays_keep_their_cached_values() {
    let bytes = workbook().save_to_buffer().unwrap();
    let rows = "<row r=\"20\">\
        <c r=\"D20\" t=\"e\" cm=\"1\"><f t=\"array\" ref=\"D20\">B1:B9*2</f><v>#SPILL!</v></c>\
        <c r=\"E20\" cm=\"1\"><f t=\"array\" ref=\"E20\">SUM(B1:B9)</f><v>777</v></c></row>";
    let xml = part_text(&bytes, SHEET_PART).replace("</sheetData>", &format!("{rows}</sheetData>"));
    let mut wb = Workbook::open_from_buffer(&with_part(&bytes, SHEET_PART, xml)).unwrap();
    wb.calculate_all().unwrap();
    assert_eq!(cached(&wb, "D20"), Some(error("#SPILL!")));
    assert_eq!(cached(&wb, "E20"), Some(number(45.0)));
}

#[test]
fn references_to_several_sheets_never_read_one_of_them() {
    check_cached(&[
        ("SUM(Sheet1:Data!B1)", number(1.0)),
        ("SUM('Q1:Q4'!A1)", number(100.0)),
    ]);
    let unsupported = [
        "SUM(Q1:Q4!A1)",
        "SUM(Q1:Q4!A1:B2)",
        "SUM(B1:Data!B2)",
        "SUM(Sheet1!B1:Data!B9)",
        "ROWS(B1:Data!B2)",
    ];
    check_cached(&unsupported.map(|formula| (formula, number(777.0))));
    check_cached(&[
        ("SUM(Sheet1!B1:Sheet1!B9)", number(45.0)),
        ("SUM(Sheet1!B1:SHEET1!B9)", number(45.0)),
    ]);

    // Without a cached value the result is an error. Read as a range from Q1
    // to A1, the formula in B1 of Q4 would also refer to itself.
    let mut wb = workbook();
    for (row, formula) in (20..).zip(unsupported) {
        if let Ok(value) = wb.evaluate_formula(SHEET, formula) {
            assert_eq!(value, error("#REF!"), "{formula}");
        }
        wb.set_cell_formula(SHEET, &format!("D{row}"), formula)
            .unwrap();
    }
    wb.set_cell_formula("Q4", "B1", "SUM(Q1:Q4!A1)").unwrap();
    wb.calculate_all().unwrap();
    for (row, formula) in (20..).zip(unsupported) {
        let value = cached(&wb, &format!("D{row}"));
        assert!(
            value == Some(error("#REF!")) || value == Some(error("#VALUE!")),
            "{formula} gave {value:?}"
        );
    }

    // The evaluator itself, with another provider.
    let mut cells = CellSnapshot::new("One".to_string());
    cells.set_cell("One", 1, 1, number(1.0));
    for (formula, expected) in [
        ("SUM(A1:Two!B2)", error("#REF!")),
        ("SUM(One!A1:Two!B2)", error("#REF!")),
        ("SUM(One!A1:one!B2)", number(1.0)),
    ] {
        let expr = parse_formula(formula).unwrap();
        assert_eq!(evaluate(&expr, &cells).unwrap(), expected, "{formula}");
    }
}

#[test]
fn functions_over_a_missing_sheet_give_ref_errors() {
    for formula in [
        "COUNTIF(Missing!A1:A3,1)",
        "COUNTIFS(B1:B3,1,Missing!A1:A3,1)",
        "SUMIF(Missing!A1:A3,1)",
        "SUMIF(B1:B3,1,Missing!A1:A3)",
        "SUMIFS(B1:B3,Missing!A1:A3,1)",
        "AVERAGEIF(Missing!A1:A3,1)",
        "COUNTBLANK(Missing!A1:A3)",
        "VLOOKUP(1,Missing!A1:B3,2,FALSE)",
        "VLOOKUP(1,Missing!A1:B3,2)",
        "HLOOKUP(1,Missing!A1:B3,2,FALSE)",
        "MATCH(1,Missing!A:A,0)",
        "LOOKUP(1,Missing!A1:A3)",
        "INDEX(Missing!A1:A3,2)",
        "ROWS(Missing!A1:A3)",
        "ROW(Missing!A5)",
    ] {
        check_cached(&[(formula, error("#REF!"))]);
        let wb = workbook();
        let value = wb.evaluate_formula(SHEET, formula).unwrap();
        assert_eq!(value, error("#REF!"), "{formula}");
    }
    // These count an error, or take it as a value.
    check_cached(&[
        ("COUNT(Missing!A1:A3)", number(0.0)),
        ("COUNTA(Missing!A1:A3)", number(1.0)),
        ("ISERROR(COUNTIF(Missing!A1:A3,1))", CellValue::Bool(true)),
        ("IFERROR(VLOOKUP(1,Missing!A1:B3,2,FALSE),5)", number(5.0)),
    ]);
}

#[test]
fn evaluate_formula_parses_each_referenced_formula_once() {
    const ROWS: usize = 5_000;
    let mut wb = Workbook::new();
    wb.set_cell_value(SHEET, "B1", 1.0).unwrap();
    let mut texts = 0;
    for row in 2..=ROWS {
        // Two reads of the cell above, over a chain much longer than the
        // evaluator nests.
        let formula = format!("B{0}+B{0}-B{0}+1", row - 1);
        texts += formula.len();
        set_cached(&mut wb, &format!("B{row}"), &formula);
    }
    for formula in ["B5000", "MAX(B4000:B5000)", "B5000+B2500-B2500"] {
        let limits = FormulaLimits {
            operation_input_bytes: (texts + formula.len()) as u64,
            ..FormulaLimits::secure_default()
        };
        assert_eq!(
            wb.evaluate_formula_with_limits(SHEET, formula, limits)
                .unwrap(),
            number(ROWS as f64),
            "{formula}"
        );
        let too_few = FormulaLimits {
            operation_input_bytes: limits.operation_input_bytes - 1,
            ..limits
        };
        assert!(wb
            .evaluate_formula_with_limits(SHEET, formula, too_few)
            .is_err());
    }
}

/// Array constants and operators between references.
#[test]
fn array_constants_and_reference_operators_are_calculated() {
    check_cached(&[
        ("{1,2;3,4}", number(1.0)),
        ("SUM({1,2,3})", number(6.0)),
        ("SUM(LARGE(B1:B9,{1,2,3}))", number(24.0)),
        ("ROWS({1;2})", number(2.0)),
        ("SUM(B1:INDEX(B1:B9,3))", number(6.0)),
        ("ROWS(B1:INDEX(B1:B9,3))", number(3.0)),
        ("COLUMN((B1,C1))", error("#REF!")),
        ("SUM((B1:B2,B4))", number(7.0)),
        ("B1,B2", error("#VALUE!")),
        ("SUM(A1:B2 B1:C3)", number(3.0)),
        ("SUM(A1:B2 (B1:C3))", number(3.0)),
        ("SUM(B1:B2:B4)", number(10.0)),
        ("B1:B9 A2:C2", number(2.0)),
        ("SUM(#REF!:B3)", error("#REF!")),
        ("IFERROR(SUM({1,2}),0)", number(3.0)),
        ("ISERROR(B1:B9 A2:C2)", CellValue::Bool(false)),
        ("ISERROR(B1:B2 A4:C5)", CellValue::Bool(true)),
        ("IF(TRUE,1,{1,2})", number(1.0)),
        ("COUNT({1,2},Missing!A1)", number(2.0)),
        ("INDEX((B1:B2,B4:B5),2,1,2)", number(5.0)),
        // A parameter that takes a reference takes no value.
        ("SUMIF(IF({1},B1:B3),2)", error("#VALUE!")),
        ("COUNTIF(IF(ROWS({1}),2),2)", error("#VALUE!")),
    ]);
}

/// Calls of expressions have a syntax tree that nothing calculates yet.
#[test]
fn a_formula_without_a_known_result_never_gives_one() {
    let formulas = [
        "ISBLANK(IF({1;1},B1:B2))",
        // No function may take the failure for an error value or skip it.
        "IFERROR(SUM(ISBLANK(IF({1;1},B1:B2))+0),0)",
        "IF(FALSE,ISBLANK(IF({1;1},B1:B2)),3)",
        "SUM({1,2},ISBLANK(IF({1;1},B1:B2)))",
    ];
    check_cached(&formulas.map(|formula| (formula, number(777.0))));

    let mut wb = workbook();
    for (row, formula) in (20..).zip(formulas) {
        assert!(wb.evaluate_formula(SHEET, formula).is_err(), "{formula}");
        wb.set_cell_formula(SHEET, &format!("D{row}"), formula)
            .unwrap();
    }
    wb.calculate_all().unwrap();
    for (row, formula) in (20..).zip(formulas) {
        let value = cached(&wb, &format!("D{row}"));
        assert_eq!(value, Some(error("#VALUE!")), "{formula}");
    }

    let cells = CellSnapshot::new(SHEET.to_string());
    let expr = parse_formula("ISBLANK(IF({1;1},B1:B2))").unwrap();
    assert!(evaluate(&expr, &cells).is_err());
    let expr = parse_formula("F(1)(2)").unwrap();
    assert_eq!(evaluate(&expr, &cells).unwrap(), error("#NAME?"));
    let expr = parse_formula("SUM({1,2})").unwrap();
    assert_eq!(evaluate(&expr, &cells).unwrap(), number(3.0));

    // A name that nothing defines.
    for formula in ["Sheet1!Twice(2)", "Twice(1)(2)"] {
        check_cached(&[(formula, number(777.0))]);
        let value = workbook().evaluate_formula(SHEET, formula).unwrap();
        assert_eq!(value, error("#NAME?"), "{formula}");
    }
}

/// The operators @ and # are the functions that files hold for them.
#[test]
fn intersection_and_spill_operators_are_calculated() {
    for (formula, stored, typed) in [
        ("@B1:B9", error("#VALUE!"), number(1.0)),
        ("_xlfn.SINGLE(B1:B9)", error("#VALUE!"), number(1.0)),
        ("B1#", error("#REF!"), error("#REF!")),
        ("_xlfn.ANCHORARRAY(B1)", error("#REF!"), error("#REF!")),
    ] {
        check_cached(&[(formula, stored)]);
        let value = workbook().evaluate_formula(SHEET, formula).unwrap();
        assert_eq!(value, typed, "{formula}");
    }
}
