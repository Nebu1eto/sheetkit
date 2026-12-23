//! Calculation of workbooks as Excel writes them: shared formulas, formulas
//! that SheetKit cannot calculate, and references to other sheets.
//! `evaluate_formula` and `calculate_all` must agree on all of them.

mod support;

use std::collections::BTreeMap;

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::formula::FormulaLimits;
use sheetkit_core::workbook::Workbook;
use support::package::{part_text, with_part};

const SHEET: &str = "Sheet1";
const SHEET_PART: &str = "xl/worksheets/sheet1.xml";

/// An untrusted workbook with the sheets Sheet1, which holds `rows`, and Data.
fn workbook(rows: &str) -> Workbook {
    let mut wb = Workbook::new();
    wb.new_sheet("Data").unwrap();
    wb.set_cell_value("Data", "A1", 99.0).unwrap();
    wb.set_cell_value(SHEET, "A1", 0.0).unwrap();
    let bytes = wb.save_to_buffer().unwrap();
    let xml = part_text(&bytes, SHEET_PART);
    let (head, rest) = xml.split_once("<sheetData>").unwrap();
    let (_, tail) = rest.split_once("</sheetData>").unwrap();
    let xml = format!("{head}<sheetData>{rows}</sheetData>{tail}");
    Workbook::open_from_buffer(&with_part(&bytes, SHEET_PART, xml)).unwrap()
}

fn number(value: f64) -> CellValue {
    CellValue::Number(value)
}

fn text(value: &str) -> CellValue {
    CellValue::String(value.to_string())
}

fn error(code: &str) -> CellValue {
    CellValue::Error(code.to_string())
}

/// The cached result of the formula in `cell`.
fn cached(wb: &Workbook, cell: &str) -> Option<CellValue> {
    match wb.get_cell_value(SHEET, cell).unwrap() {
        CellValue::Formula { result, .. } => result.map(|value| *value),
        value => panic!("{cell} should hold a formula, got {value:?}"),
    }
}

/// Checks the value of each cell, read by `evaluate_formula` before anything
/// is calculated, then stored by `calculate_all`, then read again.
fn check(wb: &mut Workbook, cells: &[(&str, CellValue)]) {
    for (cell, expected) in cells {
        let value = wb.evaluate_formula(SHEET, cell).unwrap();
        assert_eq!(&value, expected, "{cell} read by evaluate_formula");
    }
    wb.calculate_all().unwrap();
    for (cell, expected) in cells {
        assert_eq!(cached(wb, cell).as_ref(), Some(expected), "{cell} stored");
        let value = wb.evaluate_formula(SHEET, cell).unwrap();
        assert_eq!(&value, expected, "{cell} read after calculate_all");
    }
}

/// A1:A3 with 1, 2, 3 and B1:B3 filled down from `A1*2`, with the cached
/// values 2, 4, 6 and their sum in B4.
const FILL_DOWN: &str = r#"
<row r="1"><c r="A1"><v>1</v></c>
  <c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f><v>2</v></c></row>
<row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/><v>4</v></c></row>
<row r="3"><c r="A3"><v>3</v></c><c r="B3"><f t="shared" si="0"/><v>6</v></c></row>
<row r="4"><c r="B4"><f>SUM(B1:B3)</f><v>12</v></c></row>"#;

#[test]
fn shared_formula_followers_are_calculated() {
    let mut wb = workbook(FILL_DOWN);
    for (cell, value) in [("A1", 100.0), ("A2", 200.0), ("A3", 300.0)] {
        wb.set_cell_value(SHEET, cell, value).unwrap();
    }
    assert_eq!(
        wb.evaluate_formula(SHEET, "SUM(B1:B3)+B2").unwrap(),
        number(1600.0)
    );
    check(
        &mut wb,
        &[
            ("B1", number(200.0)),
            ("B2", number(400.0)),
            ("B3", number(600.0)),
            ("B4", number(1200.0)),
        ],
    );

    // The group stays shared in the file.
    let bytes = wb.save_to_buffer().unwrap();
    assert!(part_text(&bytes, SHEET_PART).contains("<f t=\"shared\" si=\"0\"/><v>400</v>"));
}

#[test]
fn unusual_shared_groups_are_calculated() {
    let mut wb = workbook(
        r#"
<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" si="0"/><v>0</v></c></row>
<row r="2"><c r="A2"><v>2</v></c>
  <c r="B2"><f t="shared" ref="D1:D9" si="0">A2+Data!$A$1</f><v>0</v></c></row>
<row r="3"><c r="A3"><v>3</v></c><c r="B3"><f t="shared" si="0">A3*7</f><v>0</v></c></row>
<row r="4"><c r="B4"><f t="shared" si="5"/><v>41</v></c><c r="C4"><f>B4+1</f></c></row>
<row r="5"><c r="B5"><f t="shared" si="5"/></c><c r="C5"><f>B5+1</f></c></row>"#,
    );
    check(
        &mut wb,
        &[
            // A follower above its master, which lies outside its own range.
            ("B1", number(100.0)),
            ("B2", number(101.0)),
            // A member with text of its own.
            ("B3", number(21.0)),
            // Members of a group without a master keep what they have.
            ("B4", number(41.0)),
            ("C4", number(42.0)),
            ("C5", number(1.0)),
        ],
    );
    assert_eq!(cached(&wb, "B5"), None);
}

#[test]
fn a_long_chain_of_followers_is_evaluated_once_per_cell() {
    const ROWS: u32 = 12_000;
    let mut rows = String::from(
        "<row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\"><v>1</v></c></row>\
         <row r=\"2\"><c r=\"A2\"><v>1</v></c>\
         <c r=\"B2\"><f t=\"shared\" ref=\"B2:B12000\" si=\"3\">B1+A2</f></c></row>",
    );
    for row in 3..=ROWS {
        rows.push_str(&format!(
            "<row r=\"{row}\"><c r=\"A{row}\"><v>1</v></c>\
             <c r=\"B{row}\"><f t=\"shared\" si=\"3\"/></c></row>"
        ));
    }
    let mut wb = workbook(&rows);
    // Each cell takes three steps, one per node of its formula. A chain that
    // is resolved in parts starts some formulas a second time.
    let limits = FormulaLimits {
        operation_evaluation_steps: u64::from(ROWS) * 5,
        ..FormulaLimits::secure_default()
    };
    for formula in ["B12000", "MAX(B11000:B12000)", "B12000+B6000-B6000"] {
        assert_eq!(
            wb.evaluate_formula_with_limits(SHEET, formula, limits)
                .unwrap(),
            number(f64::from(ROWS)),
            "{formula}"
        );
    }
    wb.calculate_all().unwrap();
    assert_eq!(cached(&wb, "B12000"), Some(number(f64::from(ROWS))));
}

#[test]
fn cycles_through_followers_are_reported_when_they_are_reached() {
    // B1 = B2, its follower B2 = B3, and B3 = B1.
    let mut wb = workbook(
        r#"
<row r="1"><c r="B1"><f t="shared" ref="B1:B2" si="0">B2</f><v>1</v></c></row>
<row r="2"><c r="B2"><f t="shared" si="0"/><v>1</v></c></row>
<row r="3"><c r="B3"><f>B1</f><v>1</v></c></row>"#,
    );
    for formula in ["B2", "IFERROR(SUM(B1:B3),0)", "IF(TRUE,B1,0)"] {
        assert!(
            matches!(
                wb.evaluate_formula(SHEET, formula),
                Err(Error::CircularReference { .. })
            ),
            "{formula}"
        );
    }
    assert_eq!(
        wb.evaluate_formula(SHEET, "IF(FALSE,B2,0)").unwrap(),
        number(0.0)
    );
    assert!(matches!(
        wb.calculate_all(),
        Err(Error::CircularReference { .. })
    ));
    assert_eq!(cached(&wb, "B2"), Some(number(1.0)));
}

/// ROW, ROWS, COLUMN and COLUMNS look at the position of a reference and not at
/// its cells, so the reference may include the cell of the formula.
#[test]
fn position_functions_do_not_depend_on_the_cells_of_their_reference() {
    let cell = |name: &str, formula: &str| format!("<c r=\"{name}\"><f>{formula}</f><v>0</v></c>");
    let mut wb = workbook(&format!(
        "<row r=\"3\">{}</row><row r=\"4\">{}{}{}</row><row r=\"5\">{}{}{}{}{}</row>\
         <row r=\"6\">{}{}{}</row>",
        cell("A3", "ROWS($1:3)"),
        cell("A4", "ROW(A5)*10+A3"),
        cell("B4", "SUM(COLUMN(B4),COLUMNS($A4:B4))"),
        cell("C4", "COLUMNS(A:C)"),
        cell("A5", "ROWS(A$1:A5)"),
        cell("B5", "row(B5)+A4"),
        cell("C5", "IF(ROW(Sheet1!C5)=5,ADDRESS(ROW(C5),COLUMN(C5)),C4)"),
        cell("D5", "ROW(E5)"),
        cell("E5", "COLUMN(D5)+D5"),
        cell("A6", "SUM(A3:A5)"),
        cell("B6", "ROW(INDEX(A1:B6,A3,1))+COLUMN(INDEX(B6:C6,2))"),
        cell(
            "C6",
            "ROWS(INDEX(A1:C6,0,1))*COLUMNS(INDEX(INDEX(A1:C6,0,0),1,0))"
        ),
    ));
    check(
        &mut wb,
        &[
            ("A3", number(3.0)),
            ("A4", number(53.0)),
            ("B4", number(4.0)),
            ("C4", number(3.0)),
            ("A5", number(5.0)),
            ("B5", number(58.0)),
            ("C5", text("$C$5")),
            ("D5", number(5.0)),
            ("E5", number(9.0)),
            ("A6", number(61.0)),
            ("B6", number(6.0)),
            ("C6", number(18.0)),
        ],
    );
}

#[test]
fn a_cycle_beside_a_position_function_is_reported() {
    for formula in [
        "ROW(A5)+A5",
        "ROWS(A1:A5)+SUM(A1:A5)",
        "ROW(INDEX(A1:A5,A5))",
        "COLUMNS(INDEX(INDEX(A1:B5,0,A5),1))",
        "SUM(INDEX(A1:A5,5))",
        "INDEX(A1:A5,2)",
        "ADDRESS(A5,1)",
        "ROW(A1)+B5",
    ] {
        let mut wb = workbook(&format!(
            "<row r=\"5\"><c r=\"A5\"><f>{formula}</f><v>7</v></c>\
             <c r=\"B5\"><f>ROW(A5)*A5</f><v>7</v></c></row>"
        ));
        assert!(
            matches!(wb.calculate_all(), Err(Error::CircularReference { .. })),
            "{formula}"
        );
        assert_eq!(cached(&wb, "A5"), Some(number(7.0)), "{formula}");
    }
}

#[test]
fn formulas_that_cannot_be_calculated_keep_their_cached_values() {
    let mut wb = workbook(
        r#"
<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>SUM(Sales)</f><v>123</v></c>
  <c r="C1"><f>B1+A1</f><v>0</v></c></row>
<row r="2"><c r="A2"><v>2</v></c><c r="B2"><f>_xlfn.IFS(A1=1,5,TRUE,6)</f><v>5</v></c>
  <c r="C2"><f>SUM(B1:B12)</f><v>0</v></c></row>
<row r="3"><c r="A3"><v>3</v></c><c r="B3"><f>SUM(Table1[Qty])</f><v>77</v></c></row>
<row r="4"><c r="B4"><f>_xlfn.XLOOKUP(1,A1:A3,A1:A3)</f><v>1</v></c></row>
<row r="5"><c r="B5"><f t="array" ref="B5">SUM(A1:A3*A1:A3)</f><v>14</v></c></row>
<row r="6"><c r="B6"><f>SUM({1,2;3,4})</f><v>10</v></c></row>
<row r="7"><c r="B7"><f>[1]Prices!$A$1*2</f><v>8</v></c></row>
<row r="8"><c r="B8"><f>'[1]Unit prices'!A1</f><v>9</v></c></row>
<row r="9"><c r="B9"><f>SUM('Sheet1:Data'!A1)</f><v>100</v></c></row>
<row r="10"><c r="B10"><f t="dataTable" ref="B10:B11" dt2D="0" dtr="0" r1="A1"/><v>30</v></c></row>
<row r="11"><c r="B11"><v>31</v></c></row>
<row r="12"><c r="B12"><f t="array" ref="B12:B13">A1:A2</f><v>1</v></c>
  <c r="C12" t="str"><f>_xlfn.TEXTJOIN(",",TRUE,A1:A3)</f><v>1,2,3</v></c>
  <c r="D12"><f>C12&amp;"!"</f></c></row>
<row r="13"><c r="B13"><v>2</v></c></row>"#,
    );
    let sum = 123.0 + 5.0 + 77.0 + 1.0 + 14.0 + 10.0 + 8.0 + 9.0 + 100.0 + 30.0 + 31.0 + 1.0;
    check(
        &mut wb,
        &[
            ("B1", number(123.0)),
            ("B2", number(5.0)),
            ("B3", number(77.0)),
            ("B4", number(1.0)),
            ("B5", number(14.0)),
            ("B6", number(10.0)),
            ("B7", number(8.0)),
            ("B8", number(9.0)),
            ("B9", number(100.0)),
            ("B10", number(30.0)),
            ("B12", number(1.0)),
            ("C12", text("1,2,3")),
            ("C1", number(124.0)),
            ("C2", number(sum)),
            ("D12", text("1,2,3!")),
        ],
    );
}

#[test]
fn a_formula_without_a_cached_value_becomes_an_error() {
    let mut wb = workbook(
        r#"
<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>NOSUCH(1)</f></c><c r="C1"><f>B1+1</f></c></row>
<row r="2"><c r="B2"><f>Twice(1)(2)</f></c><c r="C2"><f>SUM(B2,A1)</f></c></row>
<row r="3"><c r="B3"><f>IFERROR(NOSUCH(1),4)</f></c><c r="C3"><f>B3+1</f></c></row>
<row r="4"><c r="B4"><f>ISBLANK(IF({1;1},A1:A2))</f></c><c r="C4"><f>SUM(B4,A1)</f></c></row>"#,
    );
    check(
        &mut wb,
        &[
            ("B1", error("#NAME?")),
            ("C1", error("#NAME?")),
            ("B2", error("#NAME?")),
            ("C2", error("#NAME?")),
            ("B3", number(4.0)),
            ("C3", number(5.0)),
            // Nobody knows Excel's result.
            ("B4", error("#VALUE!")),
            ("C4", error("#VALUE!")),
        ],
    );
}

#[test]
fn array_formulas_that_only_aggregate_are_calculated() {
    let mut wb = workbook(
        r#"
<row r="1"><c r="A1"><v>1</v></c>
  <c r="B1" cm="1" vm="2"><f t="array" ref="B1">SUM(A1:A2)*2</f><v>0</v></c>
  <c r="C1" cm="1" vm="2"><f t="array" ref="C1">MAX(A1:A2)</f><v>2</v></c></row>
<row r="2"><c r="A2"><v>2</v></c></row>"#,
    );
    check(&mut wb, &[("B1", number(6.0)), ("C1", number(2.0))]);

    // The value metadata goes with the replaced value of B1 only; the cell
    // metadata marks the formula as a dynamic array and stays.
    let xml = part_text(&wb.save_to_buffer().unwrap(), SHEET_PART);
    let cell = |name: &str| {
        let start = xml.find(&format!("<c r=\"{name}\"")).unwrap();
        let end = xml[start..].find('>').unwrap();
        &xml[start..start + end]
    };
    assert!(cell("B1").contains("cm=\"1\"") && !cell("B1").contains("vm="));
    assert!(cell("C1").contains("cm=\"1\"") && cell("C1").contains("vm=\"2\""));
}

#[test]
fn sheet_names_match_in_any_case_and_missing_sheets_are_ref_errors() {
    let mut wb = Workbook::new();
    wb.new_sheet("Data").unwrap();
    wb.new_sheet("Übersicht").unwrap();
    wb.set_cell_value("Data", "A1", 98.0).unwrap();
    // The formulas of the first sheet depend on formulas of later sheets, so
    // the order has to see through the spelling.
    wb.set_cell_formula("Data", "A2", "A1+1").unwrap();
    wb.set_cell_formula("Übersicht", "A1", "DATA!A2*2").unwrap();
    let cases = [
        ("data!A2", number(99.0)),
        ("'DATA'!A2+Data!A2", number(198.0)),
        ("SUM(dATA!A1:A2)", number(197.0)),
        ("SUM(data!A:A)", number(197.0)),
        ("übersicht!A1", number(198.0)),
        ("Missing!A1", error("#REF!")),
        ("Missing!A1+1", error("#REF!")),
        ("SUM(Missing!A1:B9)", error("#REF!")),
        ("SUM(Missing!A:XFD)", error("#REF!")),
        ("IFERROR(Missing!A1,7)", number(7.0)),
        ("IF(FALSE,Missing!A1,3)", number(3.0)),
    ];
    let mut cells = Vec::new();
    for (row, (formula, expected)) in cases.into_iter().enumerate() {
        let cell = format!("B{}", row + 1);
        wb.set_cell_formula(SHEET, &cell, formula).unwrap();
        assert_eq!(
            wb.evaluate_formula(SHEET, formula).unwrap(),
            expected,
            "{formula}"
        );
        cells.push((cell, expected));
    }
    let cells: Vec<_> = cells
        .iter()
        .map(|(cell, expected)| (cell.as_str(), expected.clone()))
        .collect();
    check(&mut wb, &cells);

    wb.set_cell_formula("Data", "A1", "SHEET1!B1").unwrap();
    assert!(matches!(
        wb.calculate_all(),
        Err(Error::CircularReference { .. })
    ));
}

/// SUMIF and AVERAGEIF give their last range the shape of the first one. The
/// cells that this adds are precedents like the written ones.
#[test]
fn conditional_sums_follow_the_cells_that_they_read() {
    // Each reads B2, most of them without naming it. E1 is blank: the calls that use it select the shape or the
    // place only while the formula is evaluated.
    for call in [
        "(C1:C2,1,B1)",
        "(C1:C2,1,Sheet1!B1)",
        "(INDEX(C1:D2,0,1),1,B1)",
        "(INDEX(INDEX(C1:D2,0,1),0,1),1,B1:B1)",
        "(C1:C2,1,INDEX(B1:B1,1))",
        "(INDEX(C1:D2,0,E1+1),1,B1)",
        "(INDEX(C1:C2,E1,1),1,B1)",
        "(C1:C2,1,INDEX(A1:B1,E1+2))",
        "(INDEX(A1:C2,0,E1+3),1,INDEX(A1:B2,E1,E1+2))",
        "(D2:D3,1,B2:B9)",
    ] {
        for function in ["SUMIF", "AVERAGEIF"] {
            for precedent in [
                "<f>ROW(Missing!A1)</f>",
                "<f>RAND()</f>",
                "<f>data!A2+RAND()</f>",
                "<f>B4+RANDBETWEEN(1,1000000)</f>",
                "<f>SUM(Rate)</f><v>12</v>",
                "<f>SUM(Rate)</f>",
            ] {
                let formula = format!("{function}{call}");
                let mut wb = workbook(&format!(
                    "<row r=\"1\"><c r=\"A1\"><f>{formula}</f></c>\
                       <c r=\"C1\"><v>0</v></c></row>\
                     <row r=\"2\"><c r=\"A2\"><f>{formula}+0</f></c>\
                       <c r=\"B2\">{precedent}</c><c r=\"C2\"><v>1</v></c>\
                       <c r=\"D2\"><v>1</v></c></row>\
                     <row r=\"4\"><c r=\"B4\"><f>B5*2</f></c></row>\
                     <row r=\"5\"><c r=\"B5\"><f>1+RAND()</f></c></row>"
                ));
                wb.calculate_all().unwrap();
                let expected = cached(&wb, "B2");
                assert!(expected.is_some());
                for cell in ["A1", "A2"] {
                    let context = format!("{cell}: {formula} over {precedent}");
                    assert_eq!(cached(&wb, cell), expected, "{context}");
                }
            }
        }
    }
}

#[test]
fn conditional_sums_are_cycles_only_over_the_cells_that_they_read() {
    let calculate = |cell: &str, formula: &str| {
        let row = &cell[1..];
        let mut wb = workbook(&format!(
            "<row r=\"1\"><c r=\"C1\"><v>1</v></c><c r=\"D1\"><v>7</v></c></row>\
             <row r=\"{row}\"><c r=\"{cell}\"><f>{formula}</f></c></row>"
        ));
        wb.calculate_all().map(|()| cached(&wb, cell))
    };
    for formula in [
        "SUMIF(C1:C2,1,B1)",
        "AVERAGEIF(C1:C2,1,B1)",
        "SUMIF(INDEX(C1:C2,0,1),1,B1)",
        "SUMIF(C1:C2,1,INDEX(A1:B1,2))",
        // The branch that is not taken counts, as without INDEX.
        "IF(FALSE,SUMIF(C1:C2,1,INDEX(B1:B1,1)),0)",
        // They read B2 only because of what the cells hold.
        "SUMIF(INDEX(C1:D2,0,C1),1,B1)",
        "SUMIF(INDEX(C1:C2,A1,1),1,B1)",
        "SUMIF(C1:C2,1,INDEX(A1:B1,C1+1))",
        "SUM(INDEX(A1:B2,C1+1,2))",
    ] {
        let result = calculate("B2", formula);
        assert!(
            matches!(result, Err(Error::CircularReference { .. })),
            "{formula}: {result:?}"
        );
    }
    // None of them reads D4, which all of them name.
    for formula in [
        "SUMIF(C1:C2,1,D1:D9)",
        "SUMIF(INDEX(C1:C2,0,1),1,D1:D9)",
        "AVERAGEIF(INDEX(INDEX(C1:D2,0,0),,TRUE),1,D1:D9)",
        "SUMIF(C1:C2,1,INDEX(D1:D9,1))",
        "SUMIF(INDEX(C1:C9,-(-1)),1,INDEX(C1:D9,1,2))",
        "SUMIF(INDEX(C1:C2,0,C1),1,D1:D9)",
        "SUMIF(C1:C2,1,INDEX(D1:D9,C1))",
        "SUM(INDEX(D1:D9,1))",
        "SUM(INDEX(D1:D9,C1))",
        "MAX(INDEX(C1:D9,C1,0))",
        "VLOOKUP(1,INDEX(C1:D9,1,0),2,FALSE)",
        "SUM(_xlfn.INDEX(D1:D9,1))",
        "SUM(INDEX(D1:D9,1),IFERROR(SUM(INDEX(D1:D9,10)),0))",
        "IF(C1=1,SUM(INDEX(D1:D9,C1)),SUM(INDEX(D1:D9,C1+3)))",
        // The first argument is an error, so nothing is added.
        "IFERROR(SUMIF(INDEX(C1:D4,0,C1+8),1,D1),7)",
    ] {
        let sum = calculate("D4", formula);
        assert_eq!(sum.unwrap(), Some(number(7.0)), "{formula}");
    }
}

/// Whether `edges`, which list what each node reads, hold a cycle.
fn has_cycle(edges: &BTreeMap<(u32, u32), Vec<(u32, u32)>>) -> bool {
    let mut open = edges.clone();
    loop {
        let before = open.len();
        let nodes: Vec<_> = open.keys().copied().collect();
        open.retain(|_, reads| reads.iter().any(|read| nodes.contains(read)));
        if open.is_empty() || open.len() == before {
            return !open.is_empty();
        }
    }
}

/// INDEX calls over the whole block of formulas, the calling one included. The
/// calculation must fail exactly when the cells that the formulas read make a
/// cycle, and otherwise store values that follow from each other.
#[test]
fn index_calls_are_cycles_only_over_the_cells_that_they_select() {
    const SIZE: u32 = 4;
    /// xorshift64.
    struct Rng(u64);
    impl Rng {
        fn below(&mut self, bound: u32) -> u32 {
            self.0 ^= self.0 << 13;
            self.0 ^= self.0 >> 7;
            self.0 ^= self.0 << 17;
            ((self.0 >> 32) % u64::from(bound)) as u32
        }

        /// `value` as a constant, a cell with a number or a cell with a formula.
        fn number(&mut self, value: u32) -> String {
            match self.below(3) {
                0 => value.to_string(),
                1 => format!("F{}", value + 1),
                _ => format!("G{}", value + 1),
            }
        }

        /// A formula and the cells of the block that it reads.
        fn formula(&mut self) -> (String, Vec<(u32, u32)>) {
            let (col, row) = (1 + self.below(SIZE), 1 + self.below(SIZE));
            let (other_col, other_row) = (1 + self.below(SIZE), 1 + self.below(SIZE));
            let (c, r) = (self.number(col), self.number(row));
            let (c2, r2) = (self.number(other_col), self.number(other_row));
            let all = self.number(0);
            let one = self.number(1);
            let other = name((other_col, other_row));
            let lines = 1..=SIZE;
            match self.below(8) {
                0 | 1 => (format!("SUM(INDEX(A1:D4,{r},{c}))"), vec![(col, row)]),
                2 => (
                    format!("SUMIF(INDEX(A1:D4,{r},{c}),\">-1\",INDEX(A1:D4,{r2},{c2}))"),
                    vec![(col, row), (other_col, other_row)],
                ),
                3 => (
                    format!("SUMIF(INDEX(A1:D4,{all},{c}),\">-1\",INDEX(A1:D4,{one},{c2}))"),
                    lines
                        .flat_map(|row| [(col, row), (other_col, row)])
                        .collect(),
                ),
                4 => (
                    format!("SUMIF(INDEX(A1:D4,{r},{all}),\">-1\",INDEX(A1:D4,{r2},{one}))"),
                    lines
                        .flat_map(|col| [(col, row), (col, other_row)])
                        .collect(),
                ),
                5 => (
                    format!("SUMIF(INDEX(A1:D4,{all},{c}),\">-1\",{other})"),
                    lines
                        .flat_map(|line| [(col, line), (other_col, other_row + line - 1)])
                        .collect(),
                ),
                6 => (format!("ROW(INDEX(A1:D4,{r},{c}))"), Vec::new()),
                _ => (other, vec![(other_col, other_row)]),
            }
        }
    }
    fn name((col, row): (u32, u32)) -> String {
        format!("{}{row}", ["A", "B", "C", "D"][col as usize - 1])
    }

    let cases = std::env::var("SHEETKIT_DIFF_CASES")
        .ok()
        .and_then(|value| value.parse().ok())
        .unwrap_or(25_u32);
    let mut rng = Rng(0x2545_f491_4f6c_dd1d);
    let (mut cycles, mut calculated) = (0, 0);
    for _ in 0..cases * 10 {
        let mut wb = Workbook::new();
        // F1:F5 hold 0 to 4 and G1:G5 the same as formulas.
        for number in 0..=SIZE {
            let row = number + 1;
            wb.set_cell_value(SHEET, &format!("F{row}"), f64::from(number))
                .unwrap();
            wb.set_cell_formula(SHEET, &format!("G{row}"), "ROW()-1")
                .unwrap();
        }
        let mut edges = BTreeMap::new();
        let mut formulas = Vec::new();
        for position in 0..SIZE * SIZE {
            let position = (1 + position % SIZE, 1 + position / SIZE);
            let cell = name(position);
            if rng.below(3) > 0 {
                let value = f64::from(rng.below(4));
                wb.set_cell_value(SHEET, &cell, value).unwrap();
                continue;
            }
            let (formula, reads) = rng.formula();
            wb.set_cell_formula(SHEET, &cell, &formula).unwrap();
            formulas.push((cell, formula));
            edges.insert(position, reads);
        }

        let result = wb.calculate_all();
        if has_cycle(&edges) {
            cycles += 1;
            assert!(
                matches!(result, Err(Error::CircularReference { .. })),
                "{formulas:?}: {result:?}"
            );
            continue;
        }
        calculated += 1;
        assert!(result.is_ok(), "{formulas:?}: {result:?}");
        let values: Vec<CellValue> = formulas
            .iter()
            .map(|(cell, _)| cached(&wb, cell).unwrap())
            .collect();
        for ((cell, _), value) in formulas.iter().zip(&values) {
            wb.set_cell_value(SHEET, cell, value.clone()).unwrap();
        }
        for ((cell, formula), value) in formulas.iter().zip(&values) {
            let result = wb.evaluate_formula(SHEET, formula).unwrap();
            assert_eq!(result, *value, "{cell}: {formula} in {formulas:?}");
        }
    }
    assert!(
        cycles > cases && calculated > cases,
        "{cycles} {calculated}"
    );
}

/// Only formulas without a place in the order are ordered again, and only when
/// one of them holds a calculated INDEX selection. The defect: such a call
/// anywhere in the workbook made a direct cycle pass the limit.
#[test]
fn a_direct_cycle_beside_an_index_selection_is_charged_once() {
    let calculate = |cells: &[(&str, &str)], selected: f64, edges: u64| {
        let mut wb = Workbook::new();
        wb.set_cell_value(SHEET, "D1", selected).unwrap();
        wb.set_cell_value(SHEET, "A2", 5.0).unwrap();
        for (cell, formula) in cells {
            wb.set_cell_formula(SHEET, cell, formula).unwrap();
        }
        let limits = FormulaLimits {
            operation_dependency_edges: edges,
            ..FormulaLimits::secure_default()
        };
        let result = wb.calculate_all_with_limits(limits);
        result.map(|()| cached(&wb, cells[0].0).unwrap())
    };
    let is_cycle = |result| matches!(result, Err(Error::CircularReference { .. }));
    let is_limit = |result| matches!(result, Err(Error::ResourceLimitExceeded(_)));

    // One unit for A1, and two for D1 and the range in B1.
    let unrelated = [("A1", "A1"), ("B1", "SUM(INDEX(C1:C2,D1))")];
    assert!(is_limit(calculate(&unrelated, 1.0, 2)));
    for edges in [3, 4, 100] {
        assert!(is_cycle(calculate(&unrelated, 1.0, edges)), "{edges}");
    }

    // D1, the range, its column with formulas and A1 in it; then D1 again.
    let selection = [("A1", "SUM(INDEX(A1:A2,D1))")];
    assert!(is_limit(calculate(&selection, 2.0, 4)));
    assert_eq!(calculate(&selection, 2.0, 5).unwrap(), number(5.0));
    assert!(is_cycle(calculate(&selection, 1.0, 5)));

    // The selection is behind the direct cycle: 1 + 4 units, then A1 and D1.
    let behind = [("A1", "A1"), ("B1", "SUM(INDEX(A1:A2,D1))")];
    assert!(is_limit(calculate(&behind, 2.0, 6)));
    assert!(is_cycle(calculate(&behind, 2.0, 7)));
}

/// `#NAME?` typed into a formula is an error value like any other; only a name
/// that SheetKit cannot resolve keeps the cached value.
#[test]
fn an_error_literal_is_not_a_defined_name() {
    let mut wb = workbook(
        r#"
<row r="1"><c r="A1"><v>4</v></c><c r="B1"><f>IFERROR(#NAME?,A1)</f><v>1</v></c>
  <c r="C1"><f>IFERROR(Rate,A1)</f><v>1</v></c></row>
<row r="2"><c r="B2"><f>IF(ISERROR(#NAME?),A1*2,0)</f><v>1</v></c>
  <c r="C2"><f>A1+Sheet1!Rate</f><v>1</v></c></row>
<row r="3"><c r="B3"><f>ERROR.TYPE(#NAME?)*A1</f><v>1</v></c>
  <c r="C3"><f>COUNTIF(Rate,1)</f></c></row>
<row r="4"><c r="B4"><f>IFERROR(Sheet1!#REF!,A1)</f><v>1</v></c>
  <c r="C4"><f>ROWS(Rate)</f></c></row>"#,
    );
    for a1 in [4.0, 9.0] {
        wb.set_cell_value(SHEET, "A1", a1).unwrap();
        check(
            &mut wb,
            &[
                ("B1", number(a1)),
                ("B2", number(a1 * 2.0)),
                ("B3", number(a1 * 5.0)),
                ("B4", number(a1)),
                ("C1", number(1.0)),
                ("C2", number(1.0)),
                ("C3", error("#NAME?")),
                ("C4", error("#NAME?")),
            ],
        );
    }
}

/// Every stored value must be what its formula gives for the values stored in
/// the other cells, also after RAND and where INDEX selects a range. The
/// references of a formula point to later rows, so no formula has a cycle and
/// none is calculated in the order of the cells.
#[test]
fn stored_values_agree_with_each_other() {
    const ROWS: u64 = 8;
    let mut state = 0x9e37_79b9_7f4a_7c15_u64;
    let mut below = move |bound: u64| {
        state ^= state << 13;
        state ^= state >> 7;
        state ^= state << 17;
        state % bound
    };
    let cases = std::env::var("SHEETKIT_DIFF_CASES")
        .ok()
        .and_then(|value| value.parse().ok())
        .unwrap_or(25);
    for _ in 0..cases {
        let mut wb = Workbook::new();
        let mut formulas = Vec::new();
        for row in 1..=ROWS {
            for column in ["A", "B", "C", "D"] {
                let cell = format!("{column}{row}");
                if row == ROWS || below(3) == 0 {
                    wb.set_cell_value(SHEET, &cell, below(4) as f64).unwrap();
                    continue;
                }
                let mut reference = || {
                    let sheet = ["", "", "sheet1!"][below(3) as usize];
                    let column = ["A", "B", "C", "D"][below(4) as usize];
                    format!("{sheet}{column}{}", row + 1 + below(ROWS - row))
                };
                let (first, second, third) = (reference(), reference(), reference());
                let area = format!("{first}:D{ROWS}");
                let (one, two) = (1 + below(2), below(3));
                let formula = match below(14) {
                    0 => format!("{first}+{second}"),
                    1 => format!("SUM({area},{second})"),
                    2 | 3 => format!("SUMIF({area},\">{two}\",{second})"),
                    4 => format!("SUMIF({first},{second},{area})"),
                    5 => format!("SUMIF(INDEX({area},0,{one}),\">0\",{second})"),
                    6 => format!("AVERAGEIF({area},\">=0\",INDEX({area},{one},{one}))"),
                    7 => "RAND()".to_string(),
                    8 => format!("RANDBETWEEN(0,3)+{first}"),
                    9 => format!("IF({first}>1,{second},{third})"),
                    10 => format!("ROW(INDEX(A1:D{ROWS},{one}+INT({first}),{one}))"),
                    11 => "ROW(Missing!A1)".to_string(),
                    12 => format!("IFERROR({first},{second})"),
                    _ => format!("COUNTIF({area},\">0\")*ROWS(A1:{second})"),
                };
                wb.set_cell_formula(SHEET, &cell, &formula).unwrap();
                formulas.push((cell, formula));
            }
        }
        wb.calculate_all().unwrap();

        let values: Vec<CellValue> = formulas
            .iter()
            .map(|(cell, _)| cached(&wb, cell).unwrap())
            .collect();
        for ((cell, _), value) in formulas.iter().zip(&values) {
            wb.set_cell_value(SHEET, cell, value.clone()).unwrap();
        }
        for ((cell, formula), value) in formulas.iter().zip(&values) {
            if !formula.starts_with("RAND") {
                let result = wb.evaluate_formula(SHEET, formula).unwrap();
                assert_eq!(result, *value, "{cell}: {formula} in {formulas:?}");
            }
        }
    }
}
