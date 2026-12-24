//! The operators `@` and `#`, which a file holds as calls of `_xlfn.SINGLE` and
//! `_xlfn.ANCHORARRAY`, and the functions of which Excel uses all selected cells inside
//! an argument, against results that were measured in Excel 16.118 for Mac.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::formula::parser::parse_formula;
use sheetkit_core::table::{TableColumn, TableConfig};
use sheetkit_core::workbook::Workbook;

use support::excel::{DataFile, Section, StoredArray};

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "spill_operators.tsv",
    text: include_str!("data/excel/spill_operators.tsv"),
};

#[test]
fn one_value_of_several_equals_that_of_excel() {
    EXCEL.check("single", 1e-14);
}

#[test]
fn selected_cells_are_used_as_in_excel() {
    EXCEL.check("selected", 1e-14);
}

#[test]
fn the_cells_of_a_spill_equal_those_of_excel() {
    EXCEL.check("anchor", 1e-14);
}

/// A union of cells of several sheets is #VALUE!, whatever gives its areas.
#[test]
fn unions_of_several_sheets_match_excel() {
    EXCEL.check("unions_of_sheets", 1e-14);
}

/// What FORMULATEXT shows for these formulas in ordinary cells, dynamic arrays, and
/// array formulas.
#[test]
fn formulas_are_shown_as_in_excel() {
    EXCEL.check("texts", 1e-14);
}

/// What Excel stores for operators that are typed, with the results there.
#[test]
fn typed_operators_give_what_the_stored_functions_give() {
    let workbook = EXCEL.section("anchor").workbook();
    for (typed, stored) in [
        ("SUM(P!B1:C1#)", "SUM(_xlfn.ANCHORARRAY(P!B1:C1))"),
        ("SUM((P!A1:C1)#)", "SUM(_xlfn.ANCHORARRAY((P!A1:C1)))"),
        ("P!A1:A3#", "_xlfn.ANCHORARRAY(P!A1:A3)"),
    ] {
        for formula in [typed, stored] {
            let result = workbook.evaluate_formula("P", formula).unwrap();
            assert_eq!(result, CellValue::Error("#REF!".to_string()), "{formula}");
        }
    }
    // Excel does not take a second operator.
    assert!(workbook.evaluate_formula("P", "SUM(P!A1##)").is_err());
    for (typed, stored, expected) in [
        ("SUM(A1#)", "SUM(_xlfn.ANCHORARRAY(A1))", 6.0),
        ("SUM(-P!A1#%)", "SUM(-_xlfn.ANCHORARRAY(P!A1)%)", -0.06),
        ("SUM(P!A1#^2)", "SUM(_xlfn.ANCHORARRAY(P!A1)^2)", 14.0),
        ("SUM(P!A1:P!C1#)", "SUM(P!A1:_xlfn.ANCHORARRAY(P!C1))", 16.0),
        (
            "SUM(P!A1:(P!C1#))",
            "SUM(P!A1:(_xlfn.ANCHORARRAY(P!C1)))",
            16.0,
        ),
        (
            "SUM(P!A1#:P!C1#)",
            "SUM(_xlfn.ANCHORARRAY(P!A1):_xlfn.ANCHORARRAY(P!C1))",
            16.0,
        ),
        (
            "SUM(P!A1# P!A1:A2)",
            "SUM(_xlfn.ANCHORARRAY(P!A1) P!A1:A2)",
            4.0,
        ),
        (
            "SUM(INDEX(P!A1:A3,1)#)",
            "SUM(_xlfn.ANCHORARRAY(INDEX(P!A1:A3,1)))",
            6.0,
        ),
        ("SUM(@{4;2})", "SUM(_xlfn.SINGLE({4;2}))", 4.0),
        ("SUM(P!$A$1#*2)", "SUM(_xlfn.ANCHORARRAY(P!$A$1)*2)", 12.0),
        ("SUM(C1#)", "SUM(_xlfn.ANCHORARRAY(C1))", 10.0),
        ("INDEX(A1#,2)", "INDEX(_xlfn.ANCHORARRAY(A1),2)", 1.0),
        (
            "SUM(OFFSET(A1#,1,0))",
            "SUM(OFFSET(_xlfn.ANCHORARRAY(A1),1,0))",
            3.0,
        ),
        ("SUM(@A1:A3)", "SUM(_xlfn.SINGLE(A1:A3))", 3.0),
        (
            "@SEQUENCE(3,1,4)",
            "_xlfn.SINGLE(_xlfn.SEQUENCE(3,1,4))",
            4.0,
        ),
    ] {
        for formula in [typed, stored] {
            let result = workbook.evaluate_formula("P", formula).unwrap();
            assert_eq!(result, CellValue::Number(expected), "{formula}");
        }
    }
}

/// Every way to store a formula holds a typed operator as Excel does, and the results
/// are those of the measured rows.
#[test]
fn typed_operators_are_stored_as_functions() {
    let mut workbook = EXCEL.section("anchor").workbook();
    let formulas = [
        ("SUM(P!A1#*2)", "SUM(_xlfn.ANCHORARRAY(P!A1)*2)", 12.0),
        ("@P!A1:A3", "_xlfn.SINGLE(P!A1:A3)", 1.0),
        ("@P!A1#", "_xlfn.SINGLE(_xlfn.ANCHORARRAY(P!A1))", 1.0),
        (
            "@SORT(D!A1:A3)",
            "_xlfn.SINGLE(_xlfn._xlws.SORT(D!A1:A3))",
            1.0,
        ),
        ("SUM(P!A1:P!C1#)", "SUM(P!A1:_xlfn.ANCHORARRAY(P!C1))", 16.0),
    ];
    let columns = ["CA", "CB", "CC", "CD", "CE"];
    for ((typed, stored, _), column) in formulas.iter().zip(columns) {
        let cell = format!("{column}2");
        workbook.set_cell_formula("D", &cell, typed).unwrap();
        assert_eq!(formula_of(&workbook, &cell), *stored);
        workbook.set_cell_formula("D", &cell, stored).unwrap();
        assert_eq!(formula_of(&workbook, &cell), *stored);
        let value = CellValue::Formula {
            expr: typed.to_string(),
            result: None,
        };
        workbook.set_cell_value("D", &cell, value).unwrap();
        assert_eq!(formula_of(&workbook, &cell), *stored);
    }
    let bytes = workbook.save_to_buffer().unwrap();
    let mut workbook = Workbook::open_from_buffer(&bytes).unwrap();
    workbook.calculate_all().unwrap();
    for ((_, stored, expected), column) in formulas.iter().zip(columns) {
        let cell = format!("{column}2");
        assert_eq!(formula_of(&workbook, &cell), *stored);
        assert_eq!(
            result(&workbook, &cell),
            CellValue::Number(*expected),
            "{stored}"
        );
    }
}

fn formula_of(workbook: &Workbook, cell: &str) -> String {
    match workbook.get_cell_value("D", cell).unwrap() {
        CellValue::Formula { expr, .. } => expr,
        value => panic!("{cell} holds {value:?}"),
    }
}

/// A reference to a table is stored as Excel stores it, with the name of the table
/// around the cell if it has none.
#[test]
fn typed_references_to_tables_are_stored_in_full() {
    let mut workbook = Workbook::new();
    let row = |numbers: [f64; 3]| numbers.map(CellValue::Number).to_vec();
    let rows = vec![row([20.0, 21.0, 0.0]), row([30.0, 31.0, 0.0])];
    workbook.set_sheet_data("Sheet1", rows, 2, 1).unwrap();
    let column = |name: &str| TableColumn {
        name: name.to_string(),
        totals_row_function: None,
        totals_row_label: None,
    };
    let table = TableConfig {
        name: "Wide".to_string(),
        display_name: "Wide".to_string(),
        range: "A1:C3".to_string(),
        columns: ["Qty", "Unit Price", "Sum"].map(column).to_vec(),
        ..TableConfig::default()
    };
    workbook.add_table("Sheet1", &table).unwrap();
    let formula =
        |workbook: &Workbook, cell: &str| match workbook.get_cell_value("Sheet1", cell).unwrap() {
            CellValue::Formula { expr, .. } => expr,
            value => panic!("{cell} holds {value:?}"),
        };
    let typed = |text: &str| CellValue::Formula {
        expr: text.to_string(),
        result: None,
    };
    let stored = "Wide[[#This Row],[Qty]]*2";
    workbook
        .set_cell_formula("Sheet1", "C2", "[@Qty]*2")
        .unwrap();
    assert_eq!(formula(&workbook, "C2"), stored);
    workbook
        .set_cell_value("Sheet1", "C3", typed("[@Qty]*2"))
        .unwrap();
    assert_eq!(formula(&workbook, "C3"), stored);
    let entries = vec![("C2".to_string(), typed("[@[Unit Price]]+1"))];
    workbook.set_cell_values("Sheet1", entries).unwrap();
    assert_eq!(formula(&workbook, "C2"), "Wide[[#This Row],[Unit Price]]+1");
    let rows = vec![vec![typed("SUM([Qty])")]];
    workbook.set_sheet_data("Sheet1", rows, 3, 3).unwrap();
    assert_eq!(formula(&workbook, "C3"), "SUM(Wide[Qty])");
    workbook
        .fill_formula("Sheet1", "C2:C3", "[@Qty]*2")
        .unwrap();
    assert_eq!(formula(&workbook, "C2"), stored);
    assert_eq!(formula(&workbook, "C3"), stored);
    workbook
        .set_cell_formula("Sheet1", "E3", "Wide[@Qty]")
        .unwrap();
    assert_eq!(formula(&workbook, "E3"), "Wide[[#This Row],[Qty]]");
    // Outside of the table nothing tells its name.
    workbook.set_cell_formula("Sheet1", "F3", "[@Qty]").unwrap();
    assert_eq!(formula(&workbook, "F3"), "[@Qty]");
    workbook
        .set_cell_formula("Sheet1", "C3", "[1]Data!A1")
        .unwrap();
    assert_eq!(formula(&workbook, "C3"), "[1]Data!A1");
    workbook
        .set_cell_formula("Sheet1", "C3", "[@Qty]*2")
        .unwrap();

    let bytes = workbook.save_to_buffer().unwrap();
    let mut workbook = Workbook::open_from_buffer(&bytes).unwrap();
    // The table is not read yet.
    workbook
        .set_cell_formula("Sheet1", "C2", "[@Qty]*3")
        .unwrap();
    workbook.calculate_all().unwrap();
    for (cell, expected) in [("C2", 60.0), ("C3", 60.0), ("E3", 30.0)] {
        let CellValue::Formula { result, .. } = workbook.get_cell_value("Sheet1", cell).unwrap()
        else {
            panic!("{cell} has no formula");
        };
        assert_eq!(
            result.as_deref(),
            Some(&CellValue::Number(expected)),
            "{cell}"
        );
    }
}

/// A workbook with `cells` and a dynamic array in B1, stored as if it filled one cell.
fn with_dynamic_array(cells: &[(&str, &str)], formula: &str) -> Workbook {
    let sheet = || "D".to_string();
    let array = StoredArray {
        sheet: sheet(),
        cell: "B1".to_string(),
        range: "B1".to_string(),
        formula: formula.to_string(),
        value: "0".to_string(),
        is_dynamic: true,
    };
    let cells = cells.iter();
    let section = Section {
        cells: cells
            .map(|(cell, text)| (sheet(), cell.to_string(), text.to_string()))
            .collect(),
        arrays: vec![array],
        ..Section::default()
    };
    section.workbook()
}

fn result(workbook: &Workbook, cell: &str) -> CellValue {
    match workbook.get_cell_value("D", cell).unwrap() {
        CellValue::Formula { result, .. } => result.map_or(CellValue::Empty, |value| *value),
        value => value,
    }
}

/// A formula comes after the dynamic array that it reads with `#`, and this one after
/// the cells that it reads.
#[test]
fn spills_are_calculated_before_the_formulas_that_read_them() {
    let cells = [
        ("A1", "=SUM(_xlfn.ANCHORARRAY(B1))"),
        ("A2", "=ROWS(_xlfn.ANCHORARRAY(B1))"),
        ("A3", "=COUNT(_xlfn.ANCHORARRAY(OFFSET(A1,0,1)))"),
        ("A4", "=ROWS(INDIRECT(\"B1#\"))"),
        ("C1", "=C2+1"),
        ("C2", "3"),
    ];
    let mut workbook = with_dynamic_array(&cells, "_xlfn.SEQUENCE(C1)");
    workbook.calculate_all().unwrap();
    let expected = [("A1", 10.0), ("A2", 4.0), ("A3", 4.0), ("A4", 4.0)];
    for (cell, number) in expected {
        assert_eq!(result(&workbook, cell), CellValue::Number(number), "{cell}");
    }
    workbook.set_cell_value("D", "C2", 1.0).unwrap();
    let rows = workbook.evaluate_formula("D", "ROWS(B1#)").unwrap();
    assert_eq!(rows, CellValue::Number(2.0));
    workbook.calculate_all().unwrap();
    for (cell, number) in [("A1", 3.0), ("A2", 2.0), ("A3", 2.0), ("A4", 2.0)] {
        assert_eq!(result(&workbook, cell), CellValue::Number(number), "{cell}");
    }
}

#[test]
fn a_spill_that_reads_itself_is_a_circular_reference() {
    let mut workbook = with_dynamic_array(&[], "_xlfn.SEQUENCE(ROWS(_xlfn.ANCHORARRAY(B1)))");
    let result = workbook.calculate_all();
    assert!(
        matches!(result, Err(Error::CircularReference { .. })),
        "{result:?}"
    );
}

#[test]
fn deep_and_large_uses_give_a_result_or_a_limit() {
    let workbook = with_dynamic_array(&[("A1", "7")], "_xlfn.SEQUENCE(3)");
    for (formula, expected) in [
        ("SUM(@A:A*1)", 7.0),
        ("SUM(@A1:XFD1048576)", 7.0),
        ("SUM(SWITCH(1,1,A:A)*2)", 14.0),
        ("SUM(TAKE(A:A,500000)*2)", 14.0),
    ] {
        let result = workbook.evaluate_formula("D", formula).unwrap();
        assert_eq!(result, CellValue::Number(expected), "{formula}");
    }
    for depth in [10, 60, 500, 5_000] {
        for formula in [
            format!("{}A1:A3", "@".repeat(depth)),
            format!("SUM(B1{})", "#".repeat(depth)),
            format!("{}A1{}", "_xlfn.SINGLE(".repeat(depth), ")".repeat(depth)),
            format!(
                "{}B1{}",
                "_xlfn.ANCHORARRAY(".repeat(depth),
                ")".repeat(depth)
            ),
            format!(
                "SUM({}A1:A3{})",
                "SWITCH(1,1,".repeat(depth),
                ")".repeat(depth)
            ),
        ] {
            // Whatever it gives, it ends without a panic.
            let _ = workbook.evaluate_formula("D", &formula);
        }
    }
}

/// `A1#` stands for a spilled range, which has no spilled range of its own.
#[test]
fn a_spilled_range_cannot_spill_again() {
    let workbook = with_dynamic_array(&[], "SEQUENCE(3)");
    assert!(parse_formula("A1#").is_ok());
    for formula in ["A1##", "SUM(A1##)", "A1###"] {
        assert!(parse_formula(formula).is_err(), "{formula}");
        let result = workbook.evaluate_formula("Sheet1", formula);
        assert!(result.is_err(), "{formula}: {result:?}");
    }
}
