//! Regression tests for formula reference rewriting cost: structural edits
//! must rewrite stored formulas in time linear in their length, whatever
//! apostrophes they contain.

mod support;

use std::time::{Duration, Instant};

use sheetkit_core::cell::CellValue;
use sheetkit_core::workbook::Workbook;
use support::package::replaced;

const PLACEHOLDER: &str = "PLACEHOLDER()";

/// Quadratic rewriting needs minutes per edit on these inputs; linear
/// rewriting needs milliseconds. The bound only separates the two.
const GENEROUS_BOUND: Duration = Duration::from_secs(60);

fn formula(wb: &Workbook, sheet: &str, cell: &str) -> String {
    match wb.get_cell_value(sheet, cell).unwrap() {
        CellValue::Formula { expr, .. } => expr,
        other => panic!("expected formula at {sheet}!{cell}, got {other:?}"),
    }
}

/// Saves a workbook whose cell `Sheet1!A1` and defined name `Hostile` hold
/// `hostile` as stored formula text, bypassing the formula input limits of
/// the mutation API exactly as a file on disk would.
fn package_with_stored_formula(hostile: &str) -> Vec<u8> {
    let mut wb = Workbook::new();
    wb.new_sheet("Other Sheet").unwrap();
    wb.set_cell_formula("Sheet1", "A1", PLACEHOLDER).unwrap();
    wb.set_cell_formula("Sheet1", "B3", "'Other Sheet'!B2+A3+Sheet1!$A$4")
        .unwrap();
    wb.set_cell_formula("Other Sheet", "C1", "SUM(Sheet1!A2:A5)+'Sheet1'!B2")
        .unwrap();
    wb.set_defined_name("Hostile", PLACEHOLDER, None, None)
        .unwrap();
    let buffer = wb.save_to_buffer().unwrap();

    let buffer = replaced(&buffer, "xl/worksheets/sheet1.xml", PLACEHOLDER, hostile);
    replaced(&buffer, "xl/workbook.xml", PLACEHOLDER, hostile)
}

fn hostile_formulas() -> Vec<String> {
    vec![
        // One run of apostrophes.
        "'".repeat(200_000),
        // Even runs that never close a quoted name.
        "''a".repeat(70_000),
        // Even runs ending in a quoted name followed by a second sheet that
        // never closes.
        format!("{}':{}", "''a".repeat(35_000), "''b".repeat(35_000)),
        // Unquoted first sheets followed by never-closing quoted second sheets.
        "a:''a".repeat(40_000),
    ]
}

#[test]
fn structural_edits_rewrite_apostrophe_heavy_formulas_in_linear_time() {
    for hostile in hostile_formulas() {
        let mut wb = Workbook::open_from_buffer(&package_with_stored_formula(&hostile)).unwrap();
        let started = Instant::now();
        wb.insert_rows("Sheet1", 1, 1).unwrap();
        wb.insert_cols("Sheet1", "A", 1).unwrap();
        wb.remove_row("Sheet1", 1).unwrap();
        wb.remove_col("Sheet1", "A").unwrap();
        wb.duplicate_row("Sheet1", 1).unwrap();
        let elapsed = started.elapsed();
        assert!(
            elapsed < GENEROUS_BOUND,
            "structural edits took {elapsed:?} on a {}-byte formula",
            hostile.len()
        );

        assert_eq!(formula(&wb, "Sheet1", "A1"), hostile);
        assert_eq!(formula(&wb, "Sheet1", "A2"), hostile);
        assert_eq!(
            wb.get_defined_name("Hostile", None).unwrap().unwrap().value,
            hostile
        );
        assert_eq!(
            formula(&wb, "Sheet1", "B4"),
            "'Other Sheet'!B2+A4+Sheet1!$A$5"
        );
        assert_eq!(
            formula(&wb, "Other Sheet", "C1"),
            "SUM(Sheet1!A3:A6)+'Sheet1'!B3"
        );
    }
}

/// Formulas as written, with a row inserted before row 2 of the sheet Data,
/// with row 2 removed, and with a column inserted before B.
const EDITED: [[&str; 4]; 24] = [
    ["{1,2;3,4}&{\"A2\",TRUE,#N/A}"; 4],
    ["SUM(INDIRECT(\"A2\"):INDIRECT(\"C3\"))"; 4],
    ["SUM(Data!A1:#REF!)"; 4],
    [
        "SUM((Data!A1:A3,Data!C3))",
        "SUM((Data!A1:A4,Data!C4))",
        "SUM((Data!A1:A2,Data!C2))",
        "SUM((Data!A1:A3,Data!D3))",
    ],
    [
        "Data!A2,Data!B3",
        "Data!A3,Data!B4",
        "Data!#REF!,Data!B2",
        "Data!A2,Data!C3",
    ],
    [
        "SUM(Data!A1:B3 Data!B2:C3)",
        "SUM(Data!A1:B4 Data!B3:C4)",
        "SUM(Data!A1:B2 Data!B2:C2)",
        "SUM(Data!A1:C3 Data!C2:D3)",
    ],
    [
        "SUM(Data!A1:B3 (Data!B2:C3))",
        "SUM(Data!A1:B4 (Data!B3:C4))",
        "SUM(Data!A1:B2 (Data!B2:C2))",
        "SUM(Data!A1:C3 (Data!C2:D3))",
    ],
    [
        "SUM(Data!$B$3 (Data!A:C))",
        "SUM(Data!$B$4 (Data!A:C))",
        "SUM(Data!$B$2 (Data!A:C))",
        "SUM(Data!$C$3 (Data!A:D))",
    ],
    [
        "SUM(Data!3:3 (Data!A:C))",
        "SUM(Data!4:4 (Data!A:C))",
        "SUM(Data!2:2 (Data!A:C))",
        "SUM(Data!3:3 (Data!A:D))",
    ],
    [
        "Tariff (Data!A2:C2)",
        "Tariff (Data!A3:C3)",
        "Tariff (Data!#REF!)",
        "Tariff (Data!A2:D2)",
    ],
    [
        "SUM(Data!A2:INDEX(Data!A:B,3,2))",
        "SUM(Data!A3:INDEX(Data!A:B,3,2))",
        "SUM(Data!#REF!:INDEX(Data!A:B,3,2))",
        "SUM(Data!A2:INDEX(Data!A:C,3,2))",
    ],
    [
        "SUM(OFFSET(Data!A1,1,0):Data!B3)",
        "SUM(OFFSET(Data!A1,1,0):Data!B4)",
        "SUM(OFFSET(Data!A1,1,0):Data!B2)",
        "SUM(OFFSET(Data!A1,1,0):Data!C3)",
    ],
    [
        "SUM(Data!A1:A3:'Data'!B3)",
        "SUM(Data!A1:A4:'Data'!B4)",
        "SUM(Data!A1:A2:'Data'!B2)",
        "SUM(Data!A1:A3:'Data'!C3)",
    ],
    [
        "SUM(Data!A1 : Data!B3)",
        "SUM(Data!A1 : Data!B4)",
        "SUM(Data!A1 : Data!B2)",
        "SUM(Data!A1 : Data!C3)",
    ],
    [
        "SUM((Data!A1):(Data!B3))",
        "SUM((Data!A1):(Data!B4))",
        "SUM((Data!A1):(Data!B2))",
        "SUM((Data!A1):(Data!C3))",
    ],
    [
        "_xlfn.SINGLE(Data!B1:B3)",
        "_xlfn.SINGLE(Data!B1:B4)",
        "_xlfn.SINGLE(Data!B1:B2)",
        "_xlfn.SINGLE(Data!C1:C3)",
    ],
    [
        "-_xlfn.SINGLE(Data!B1:B3)",
        "-_xlfn.SINGLE(Data!B1:B4)",
        "-_xlfn.SINGLE(Data!B1:B2)",
        "-_xlfn.SINGLE(Data!C1:C3)",
    ],
    [
        "SUM(_xlfn.ANCHORARRAY(Data!B2))",
        "SUM(_xlfn.ANCHORARRAY(Data!B3))",
        "SUM(_xlfn.ANCHORARRAY(Data!#REF!))",
        "SUM(_xlfn.ANCHORARRAY(Data!C2))",
    ],
    [
        "SUM(_xlfn.ANCHORARRAY(Data!B3)*2)",
        "SUM(_xlfn.ANCHORARRAY(Data!B4)*2)",
        "SUM(_xlfn.ANCHORARRAY(Data!B2)*2)",
        "SUM(_xlfn.ANCHORARRAY(Data!C3)*2)",
    ],
    [
        "_xlfn.LAMBDA(_xlpm.x,_xlop.y1,_xlpm.x+Data!B3)(Data!B1,2)",
        "_xlfn.LAMBDA(_xlpm.x,_xlop.y1,_xlpm.x+Data!B4)(Data!B1,2)",
        "_xlfn.LAMBDA(_xlpm.x,_xlop.y1,_xlpm.x+Data!B2)(Data!B1,2)",
        "_xlfn.LAMBDA(_xlpm.x,_xlop.y1,_xlpm.x+Data!C3)(Data!C1,2)",
    ],
    [
        "Curry(1)(Data!B3)(2)+Data!Fn(Data!A3)",
        "Curry(1)(Data!B4)(2)+Data!Fn(Data!A4)",
        "Curry(1)(Data!B2)(2)+Data!Fn(Data!A2)",
        "Curry(1)(Data!C3)(2)+Data!Fn(Data!A3)",
    ],
    [
        "_xlfn.LET(_xlpm.a1,Data!B3,_xlpm.a1*2)",
        "_xlfn.LET(_xlpm.a1,Data!B4,_xlpm.a1*2)",
        "_xlfn.LET(_xlpm.a1,Data!B2,_xlpm.a1*2)",
        "_xlfn.LET(_xlpm.a1,Data!C3,_xlpm.a1*2)",
    ],
    [
        "LOG10 (Data!B3)",
        "LOG10 (Data!B4)",
        "LOG10 (Data!B2)",
        "LOG10 (Data!C3)",
    ],
    [
        "SUM(Rate:'Data'!B3)",
        "SUM(Rate:'Data'!B4)",
        "SUM(Rate:'Data'!B2)",
        "SUM(Rate:'Data'!C3)",
    ],
];

/// Edits of the sheet that a formula of another sheet refers to change its
/// references and nothing else, whatever syntax is around them.
#[test]
fn edits_follow_references_in_every_syntax() {
    let edits: [fn(&mut Workbook); 4] = [
        |wb| wb.insert_rows("Data", 2, 1).unwrap(),
        |wb| wb.remove_row("Data", 2).unwrap(),
        |wb| wb.insert_cols("Data", "B", 1).unwrap(),
        |wb| wb.set_sheet_name("Data", "New Name").unwrap(),
    ];
    for (index, edit) in edits.into_iter().enumerate() {
        let mut wb = Workbook::new();
        wb.new_sheet("Data").unwrap();
        for (row, texts) in (1..).zip(&EDITED) {
            wb.set_cell_formula("Sheet1", &format!("A{row}"), texts[0])
                .unwrap();
        }
        edit(&mut wb);
        for (row, texts) in (1..).zip(&EDITED) {
            // A new name of the sheet changes the name alone.
            let expected = match texts.get(index + 1) {
                Some(text) => text.to_string(),
                None => texts[0]
                    .replace("'Data'!", "Data!")
                    .replace("Data!", "'New Name'!"),
            };
            let edited = formula(&wb, "Sheet1", &format!("A{row}"));
            assert_eq!(edited, expected, "edit {index} of {}", texts[0]);
        }
    }
}
