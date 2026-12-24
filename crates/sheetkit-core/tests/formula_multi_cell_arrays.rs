//! Array formulas that fill several cells: calculation, order, limits, and
//! `Workbook::evaluate_formula_array`.

mod support;

use std::time::{Duration, Instant};

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::formula::FormulaLimits;
use sheetkit_core::workbook::Workbook;

use support::excel::DataFile;
use support::package::{part_text, with_part};

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "multi_cell_arrays.tsv",
    text: include_str!("data/excel/multi_cell_arrays.tsv"),
};

/// The stored value of a formula cell before the calculation.
const STORED: f64 = 987654.0;

/// A cell with an array formula over `range`.
fn array(cell: &str, range: &str, formula: &str) -> (String, String) {
    let formula = formula.replace('&', "&amp;").replace('<', "&lt;");
    (
        cell.to_string(),
        format!("<f t=\"array\" ref=\"{range}\">{formula}</f><v>{STORED}</v>"),
    )
}

/// A cell with an ordinary formula.
fn ordinary(cell: &str, formula: &str) -> (String, String) {
    let formula = formula.replace('&', "&amp;").replace('<', "&lt;");
    (cell.to_string(), format!("<f>{formula}</f><v>{STORED}</v>"))
}

/// A cell with a number.
fn number(cell: &str, value: f64) -> (String, String) {
    (cell.to_string(), format!("<v>{value}</v>"))
}

/// A workbook whose sheet C holds `cells`, sorted by row and column here. The sheet
/// D has 1, 2, 3 in A1:A3 and 10, a text, and TRUE in B1:B3.
fn workbook(cells: &[(String, String)]) -> Workbook {
    let mut workbook = Workbook::new();
    workbook.set_sheet_name("Sheet1", "D").unwrap();
    for (cell, value) in [
        ("A1", CellValue::Number(1.0)),
        ("A2", CellValue::Number(2.0)),
        ("A3", CellValue::Number(3.0)),
        ("B1", CellValue::Number(10.0)),
        ("B2", CellValue::String("x".to_string())),
        ("B3", CellValue::Bool(true)),
    ] {
        workbook.set_cell_value("D", cell, value).unwrap();
    }
    workbook.new_sheet("C").unwrap();
    let bytes = workbook.save_to_buffer().unwrap();
    let position = |name: &str| {
        let (col, row) = sheetkit_core::utils::cell_ref::cell_name_to_coordinates(name).unwrap();
        (row, col)
    };
    let mut cells: Vec<_> = cells.iter().collect();
    cells.sort_by_key(|(name, _)| position(name));
    let rows: String = cells
        .chunk_by(|a, b| position(&a.0).0 == position(&b.0).0)
        .map(|row| {
            let cells: String = row
                .iter()
                .map(|(name, xml)| format!("<c r=\"{name}\">{xml}</c>"))
                .collect();
            format!("<row r=\"{}\">{cells}</row>", position(&row[0].0).0)
        })
        .collect();
    let part = "xl/worksheets/sheet2.xml";
    let xml = part_text(&bytes, part);
    let data = format!("<sheetData>{rows}</sheetData>");
    let patched = xml
        .replace("<sheetData></sheetData>", &data)
        .replace("<sheetData/>", &data);
    assert_ne!(patched, xml, "the sheet C has no empty sheetData");
    Workbook::open_from_buffer(&with_part(&bytes, part, patched)).unwrap()
}

/// The value that the cell of the sheet C shows.
fn shown(workbook: &Workbook, cell: &str) -> CellValue {
    match workbook.get_cell_value("C", cell).unwrap() {
        CellValue::Formula { result, .. } => result.map_or(CellValue::Empty, |value| *value),
        value => value,
    }
}

/// Asserts the numbers that the cells show.
fn assert_numbers(workbook: &Workbook, expected: &[(&str, f64)]) {
    for (cell, value) in expected {
        assert_eq!(shown(workbook, cell), CellValue::Number(*value), "{cell}");
    }
}

fn error(code: &str) -> CellValue {
    CellValue::Error(code.to_string())
}

#[test]
fn cells_missing_from_the_file_are_added() {
    let mut wb = workbook(&[
        array("B2", "B2:C5", "D!A1:A3*2"),
        number("D3", 5.0),
        number("A4", 6.0),
        ordinary("F1", "SUM(B2:C4)"),
        ordinary("F2", "C3+0"),
        ordinary("F3", "SUMPRODUCT(B2:B4*1)"),
        ordinary("F6", "COUNT(A1:E5)"),
    ]);
    wb.calculate_all().unwrap();
    let expected = [
        ("B2", 2.0),
        ("C2", 2.0),
        ("B3", 4.0),
        ("C3", 4.0),
        ("D3", 5.0),
        ("A4", 6.0),
        ("B4", 6.0),
        ("C4", 6.0),
        ("F1", 24.0),
        ("F2", 4.0),
        ("F3", 12.0),
        ("F6", 8.0),
    ];
    assert_numbers(&wb, &expected);
    assert_eq!(shown(&wb, "B5"), error("#N/A"));
    assert_eq!(shown(&wb, "C5"), error("#N/A"));

    let saved = wb.save_to_buffer().unwrap();
    let xml = part_text(&saved, "xl/worksheets/sheet2.xml");
    assert_eq!(xml.matches("t=\"array\"").count(), 1);
    let mut again = Workbook::open_from_buffer(&saved).unwrap();
    assert_numbers(&again, &expected);
    again.calculate_all().unwrap();
    assert_numbers(&again, &expected);
    assert_eq!(
        part_text(&again.save_to_buffer().unwrap(), "xl/worksheets/sheet2.xml"),
        xml
    );
}

#[test]
fn rows_added_for_several_array_formulas_stay_in_order() {
    let mut wb = workbook(&[
        array("C2", "C2:D4", "{1,2;3,4;5,6}"),
        array("A3", "A3:B6", "{1,2;3,4;5,6;7,8}"),
        array("F1", "F1:F8", "ROW()"),
        number("B9", 9.0),
        number("E3", 5.0),
    ]);
    wb.calculate_all().unwrap();
    let saved = wb.save_to_buffer().unwrap();
    let xml = part_text(&saved, "xl/worksheets/sheet2.xml");
    let cells: Vec<_> = xml.split("<c r=\"").skip(1).collect();
    let names = cells.iter().filter_map(|cell| cell.split('"').next());
    assert_eq!(
        names.collect::<Vec<_>>().join(" "),
        "F1 C2 D2 F2 A3 B3 C3 D3 E3 F3 A4 B4 C4 D4 F4 A5 B5 F5 A6 B6 F6 F7 F8 B9"
    );
    let wb = Workbook::open_from_buffer(&saved).unwrap();
    assert_numbers(&wb, &[("D3", 4.0), ("B4", 4.0), ("A6", 7.0), ("F8", 8.0)]);
}

#[test]
fn formulas_that_read_a_member_follow_the_array_formula() {
    // Every reader stands before what it reads, and G7 is a chain of arrays.
    let mut wb = workbook(&[
        ordinary("A1", "B8"),
        ordinary("A2", "SUM(B7:B9)"),
        ordinary("A3", "C!B9&\"x\""),
        array("B7", "B7:B9", "D9:D11*2"),
        number("B8", 0.0),
        number("B9", 0.0),
        array("D9", "D9:D11", "E13:E15+1"),
        number("D10", 0.0),
        ordinary("E13", "D!A1"),
        ordinary("E14", "D!A2"),
        ordinary("E15", "D!A3"),
    ]);
    wb.calculate_all().unwrap();
    assert_numbers(
        &wb,
        &[
            ("A1", 6.0),
            ("A2", 18.0),
            ("B7", 4.0),
            ("B8", 6.0),
            ("B9", 8.0),
            ("D11", 4.0),
        ],
    );
    assert_eq!(shown(&wb, "A3"), CellValue::String("8x".to_string()));
}

#[test]
fn a_member_read_before_its_turn_is_calculated_with_its_formula() {
    // INDEX selects the cell, and the cells that it may select form a cycle with it.
    let mut wb = workbook(&[
        ordinary("A1", "SUM(INDEX(B1:B9,D!A3+1))"),
        array("B2", "B2:B3", "A1:A2*0+7"),
        array("B4", "B4:B6", "D!A1:A3*2+A3*0"),
        ordinary("A2", "SUM(INDEX(B1:B9,D!A3+3))"),
        ordinary("A3", "SUM(INDEX(B1:B9,D!A1))"),
    ]);
    wb.calculate_all().unwrap();
    assert_numbers(
        &wb,
        &[
            ("A1", 2.0),
            ("A2", 6.0),
            ("B2", 7.0),
            ("B3", 7.0),
            ("B5", 4.0),
        ],
    );
}

#[test]
fn evaluate_formula_reads_the_calculated_elements() {
    let wb = workbook(&[
        array("B2", "B2:C4", "D!A1:A3*2"),
        number("B3", STORED),
        array("B6", "B6:B7", "[1]Other!A1+1"),
        number("B7", 70.0),
        ordinary("D1", "C3+B4"),
    ]);
    for (formula, expected) in [
        ("B3", 4.0),
        ("C4+B2", 8.0),
        ("SUM(B1:C5)", 24.0),
        ("SUM(B:C)-SUM(B6:B7)", 24.0),
        ("D1", 10.0),
        ("B7", 70.0),
        ("SUM(B6:B7)", STORED + 70.0),
    ] {
        assert_eq!(
            wb.evaluate_formula("C", formula).unwrap(),
            CellValue::Number(expected),
            "{formula}"
        );
    }
    // Nothing is stored.
    assert_numbers(&wb, &[("B2", STORED), ("B3", STORED)]);
}

#[test]
fn a_cycle_through_a_member_is_an_error() {
    let cases: [&[(String, String)]; 4] = [
        &[array("A1", "A1:A3", "A3:A5*2")],
        &[array("A1", "A1:A3", "B1:B3*2"), ordinary("B2", "A3")],
        &[
            array("A1", "A1:A3", "B1:B3*2"),
            array("B1", "B1:B3", "A1:A3*2"),
        ],
        &[
            ordinary("C1", "INDEX(A1:A3,D!A2)"),
            array("A1", "A1:A3", "C1+D!A1:A3"),
        ],
    ];
    for cells in cases {
        let mut wb = workbook(cells);
        let result = wb.calculate_all();
        assert!(
            matches!(result, Err(Error::CircularReference { .. })),
            "{cells:?}: {result:?}"
        );
        assert_numbers(&wb, &[("A1", STORED)]);
        let result = wb.evaluate_formula("C", "A2");
        assert!(
            matches!(result, Err(Error::CircularReference { .. })),
            "{cells:?}: {result:?}"
        );
    }
}

#[test]
fn an_array_formula_that_cannot_be_calculated_keeps_every_cell() {
    let mut wb = workbook(&[
        array("A1", "A1:A3", "[1]Other!A1*2"),
        number("A2", 20.0),
        number("A3", 30.0),
        ordinary("B1", "SUM(A1:A3)"),
        array("C1", "C1:C2", "[1]Other!A1:A2"),
        number("C2", 40.0),
        ordinary("D1", "C2+1"),
    ]);
    wb.calculate_all().unwrap();
    assert_numbers(
        &wb,
        &[
            ("A1", STORED),
            ("A2", 20.0),
            ("A3", 30.0),
            ("B1", STORED + 50.0),
            ("C2", 40.0),
            ("D1", 41.0),
        ],
    );
}

#[test]
fn ranges_that_no_result_can_fill_keep_the_stored_value() {
    for range in [
        "A1:XFD1048576",
        "A1:C1048576",
        "A1:A9999999",
        "A1:XFE2",
        "A1:",
        ":A2",
        "A1:B2:C3",
        "$A$1:$A$3",
        "B1:B3",
        "A0:A2",
        "D!A1:A3",
    ] {
        let mut wb = workbook(&[array("A1", range, "D!A1:A3*2"), number("A2", 5.0)]);
        let start = Instant::now();
        wb.calculate_all().unwrap();
        assert!(start.elapsed() < Duration::from_secs(5), "{range}");
        assert_numbers(&wb, &[("A1", STORED), ("A2", 5.0)]);
        assert_eq!(shown(&wb, "A3"), CellValue::Empty, "{range}");
        assert_eq!(
            wb.evaluate_formula("C", "SUM(A1:A3)").unwrap(),
            CellValue::Number(STORED + 5.0)
        );
    }
}

#[test]
fn many_overlapping_ranges_take_no_longer_than_separate_ones() {
    // 20,000 ranges of 1,800,000 cells each.
    let cells: Vec<_> = (1..=20_000)
        .map(|row| {
            let cell = format!("A{row}");
            array(&cell, &format!("{cell}:B{}", row + 900_000), "1+1")
        })
        .collect();
    let mut wb = workbook(&cells);
    let start = Instant::now();
    wb.calculate_all().unwrap();
    assert!(start.elapsed() < Duration::from_secs(20));
    assert_numbers(&wb, &[("A1", STORED), ("A20000", STORED)]);
}

/// Excel does not open such a file, so that nothing says which formula counts.
#[test]
fn an_array_formula_over_a_cell_with_a_formula_keeps_its_cells() {
    let mut wb = workbook(&[
        array("A1", "A1:A3", "D!A1:A3*2"),
        ordinary("A2", "1+1"),
        number("A3", 30.0),
        array("C1", "C1:C3", "D!A1:A3*2"),
        array("C2", "C2:C4", "D!A1:A3*5"),
        number("C4", 40.0),
        ordinary("E1", "SUM(A1:A3)"),
        ordinary("E2", "C4+0"),
    ]);
    let expected = [
        ("A1", STORED),
        ("A2", 2.0),
        ("A3", 30.0),
        ("C1", STORED),
        ("C2", STORED),
        ("C4", 40.0),
        ("E1", STORED + 32.0),
        ("E2", 40.0),
    ];
    assert_eq!(
        wb.evaluate_formula("C", "SUM(A1:A3)").unwrap(),
        CellValue::Number(STORED + 32.0)
    );
    wb.calculate_all().unwrap();
    assert_numbers(&wb, &expected);
    assert_eq!(shown(&wb, "C3"), CellValue::Empty);
}

#[test]
fn a_range_from_the_last_cell_to_the_first_is_the_same_range() {
    let mut wb = workbook(&[array("B1", "C2:B1", "D!A1:A3*2"), number("B2", 50.0)]);
    wb.calculate_all().unwrap();
    assert_numbers(&wb, &[("B1", 2.0), ("C1", 2.0), ("B2", 4.0), ("C2", 4.0)]);
}

#[test]
fn an_error_that_no_file_can_store_is_stored_as_value() {
    let filter = "_xlfn._xlws.FILTER(D!A1:A3,D!A1:A3>5)";
    let mut wb = workbook(&[
        ordinary("A1", filter),
        ordinary("A2", "ERROR.TYPE(A1)"),
        array("B1", "B1:C2", filter),
        ordinary("A3", "ERROR.TYPE(C2)"),
        ordinary("A4", "ERROR.TYPE(D!C9/0)"),
    ]);
    wb.calculate_all().unwrap();
    assert_numbers(&wb, &[("A2", 14.0), ("A3", 14.0), ("A4", 2.0)]);
    for cell in ["A1", "B1", "C1", "B2", "C2"] {
        assert_eq!(shown(&wb, cell), error("#VALUE!"), "{cell}");
    }
    let xml = part_text(&wb.save_to_buffer().unwrap(), "xl/worksheets/sheet2.xml");
    assert!(!xml.contains("#CALC!"));
}

#[test]
fn row_and_column_give_the_numbers_of_each_cell() {
    let mut wb = workbook(&[array("C5", "C5:D6", "COLUMN()*10+ROW()")]);
    wb.calculate_all().unwrap();
    assert_numbers(
        &wb,
        &[("C5", 35.0), ("D5", 45.0), ("C6", 36.0), ("D6", 46.0)],
    );
}

#[test]
fn added_cells_and_repeated_text_are_charged() {
    let limits = |operation_output_bytes| FormulaLimits {
        operation_output_bytes,
        ..FormulaLimits::secure_default()
    };
    for (range, formula) in [("A1:J10000", "1+1"), ("A1:J200", "REPT(\"x\",30000)")] {
        let mut wb = workbook(&[array("A1", range, formula)]);
        let result = wb.calculate_all_with_limits(limits(4 * 1024 * 1024));
        assert!(
            matches!(result, Err(Error::ResourceLimitExceeded(_))),
            "{formula}: {result:?}"
        );
        assert_numbers(&wb, &[("A1", STORED)]);
        assert_eq!(shown(&wb, "A2"), CellValue::Empty);
        wb.calculate_all_with_limits(limits(256 * 1024 * 1024))
            .unwrap();
        assert_ne!(shown(&wb, "J200"), CellValue::Empty);
    }
}

#[test]
fn a_formula_that_replaces_the_array_formula_is_an_ordinary_one() {
    let mut wb = workbook(&[array("A1", "A1:A3", "D!A1:A3*2"), number("A2", 5.0)]);
    assert_eq!(
        wb.evaluate_formula("C", "A2").unwrap(),
        CellValue::Number(4.0)
    );
    wb.set_cell_value("C", "A1", 9.0).unwrap();
    assert_eq!(
        wb.evaluate_formula("C", "SUM(A1:A3)").unwrap(),
        CellValue::Number(14.0)
    );
}

/// The elements of `formula` as an array formula on the sheet D.
fn elements(workbook: &Workbook, formula: &str) -> Vec<Vec<CellValue>> {
    workbook.evaluate_formula_array("D", formula).unwrap()
}

fn numbers(rows: &[&[f64]]) -> Vec<Vec<CellValue>> {
    let row = |row: &&[f64]| row.iter().copied().map(CellValue::Number).collect();
    rows.iter().map(row).collect()
}

#[test]
fn evaluate_formula_array_returns_every_element() {
    let wb = workbook(&[array("A1", "A1:B2", "D!A1:A2*10")]);
    for (formula, expected) in [
        ("1+1", numbers(&[&[2.0]])),
        ("SUM(A1:A3*2)", numbers(&[&[12.0]])),
        ("A1:A3*2", numbers(&[&[2.0], &[4.0], &[6.0]])),
        ("A1:A2*{1,10}", numbers(&[&[1.0, 10.0], &[2.0, 20.0]])),
        ("INDEX(A1:A3,{3,1})", numbers(&[&[3.0, 1.0]])),
        ("C!A1:B2", numbers(&[&[10.0, 10.0], &[20.0, 20.0]])),
    ] {
        assert_eq!(elements(&wb, formula), expected, "{formula}");
    }
    assert_eq!(
        elements(&wb, "B1:C2"),
        [
            [CellValue::Number(10.0), CellValue::Empty],
            [CellValue::String("x".to_string()), CellValue::Empty],
        ]
    );
    assert_eq!(
        elements(&wb, "1/{1,0}"),
        [[CellValue::Number(1.0), error("#DIV/0!")]]
    );
    assert_eq!(elements(&wb, "NOSUCH(1)"), [[error("#NAME?")]]);
    assert_eq!(
        elements(&wb, "DATE(2024,{1,2},1)"),
        [[CellValue::Date(45292.0), CellValue::Date(45323.0)]]
    );
    // The same text as an ordinary formula gives one value.
    assert_eq!(
        wb.evaluate_formula("D", "A1:A3*2").unwrap(),
        CellValue::Number(2.0)
    );
}

#[test]
fn evaluate_formula_array_reports_what_evaluate_formula_reports() {
    let wb = workbook(&[ordinary("A1", "A2"), ordinary("A2", "A1")]);
    let message = |sheet: &str, formula: &str| {
        let value = wb.evaluate_formula(sheet, formula).unwrap_err();
        let array = wb.evaluate_formula_array(sheet, formula).unwrap_err();
        assert_eq!(value.to_string(), array.to_string(), "{formula}");
    };
    message("None", "1");
    message("D", "1+");
    message("D", "C!A1");
    let limits = FormulaLimits {
        operation_output_bytes: 1024 * 1024,
        ..FormulaLimits::secure_default()
    };
    for formula in ["ROW(1:1048576)", "A:A", "A:C"] {
        let result = wb.evaluate_formula_array_with_limits("D", formula, limits);
        assert!(
            matches!(result, Err(Error::ResourceLimitExceeded(_))),
            "{formula}"
        );
    }
    // More elements than an array may have, whatever the limits are.
    let result = wb.evaluate_formula_array("D", "A:C");
    assert!(matches!(result, Err(Error::ResourceLimitExceeded(_))));
}

#[test]
fn the_date_system_of_the_workbook_applies_to_every_element() {
    let mut wb = workbook(&[array("A1", "A1:A2", "DATE(2024,D!A1:A2,1)")]);
    wb.calculate_all().unwrap();
    assert_numbers(&wb, &[("A1", 45292.0), ("A2", 45323.0)]);
}

/// A workbook with the array formula A1:A3 = 2, 4, 6 on the sheet C, calculated,
/// and formulas that read it.
fn calculated() -> Workbook {
    let mut wb = workbook(&[
        array("A1", "A1:A3", "D!A1:A3*2"),
        ordinary("C5", "SUM(A1:A9)"),
        number("A8", 100.0),
    ]);
    wb.calculate_all().unwrap();
    assert_numbers(&wb, &[("A2", 4.0), ("A3", 6.0), ("C5", 112.0)]);
    wb
}

#[test]
fn a_value_written_to_the_first_cell_ends_the_array_formula() {
    let mut wb = calculated();
    wb.set_cell_value("C", "A1", 9.0).unwrap();
    wb.set_cell_value("C", "A2", 5.0).unwrap();
    for _ in 0..2 {
        assert_eq!(
            wb.evaluate_formula("C", "SUM(A1:A3)").unwrap(),
            CellValue::Number(20.0)
        );
        wb.calculate_all().unwrap();
        assert_numbers(&wb, &[("A1", 9.0), ("A2", 5.0), ("A3", 6.0), ("C5", 120.0)]);
    }
}

#[test]
fn rows_removed_and_inserted_move_the_array_formula() {
    let mut wb = calculated();
    wb.insert_rows("C", 1, 2).unwrap();
    wb.set_cell_value("D", "A1", 10.0).unwrap();
    wb.calculate_all().unwrap();
    assert_numbers(
        &wb,
        &[("A3", 20.0), ("A4", 4.0), ("A5", 6.0), ("C7", 130.0)],
    );

    // Without its first row the formula is gone, and the values stay.
    wb.remove_row("C", 3).unwrap();
    wb.calculate_all().unwrap();
    assert_numbers(&wb, &[("A3", 4.0), ("A4", 6.0), ("C6", 110.0)]);
}

#[test]
fn rows_and_columns_edited_inside_the_range_change_no_cell_outside_it() {
    let calculated = || {
        let mut wb = workbook(&[
            array("B2", "B2:C4", "D!A1:A3*2"),
            number("A2", 71.0),
            number("D3", 72.0),
            number("B1", 73.0),
            number("B5", 74.0),
            number("C5", 75.0),
        ]);
        wb.calculate_all().unwrap();
        wb
    };

    let mut wb = calculated();
    wb.insert_rows("C", 3, 1).unwrap();
    wb.calculate_all().unwrap();
    assert_numbers(&wb, &[("B2", 2.0), ("C3", 4.0), ("B4", 6.0), ("C4", 6.0)]);
    assert_eq!(shown(&wb, "B5"), error("#N/A"));
    assert_numbers(
        &wb,
        &[
            ("A2", 71.0),
            ("D4", 72.0),
            ("B1", 73.0),
            ("B6", 74.0),
            ("C6", 75.0),
        ],
    );

    let mut wb = calculated();
    wb.remove_row("C", 3).unwrap();
    wb.remove_col("C", "C").unwrap();
    wb.calculate_all().unwrap();
    assert_numbers(
        &wb,
        &[
            ("B2", 2.0),
            ("B3", 4.0),
            ("A2", 71.0),
            ("B1", 73.0),
            ("B4", 74.0),
        ],
    );
    assert_eq!(shown(&wb, "C2"), CellValue::Empty);

    // The copy of the last row holds values.
    let mut wb = calculated();
    wb.duplicate_row("C", 4).unwrap();
    wb.calculate_all().unwrap();
    assert_numbers(
        &wb,
        &[
            ("B2", 2.0),
            ("B4", 6.0),
            ("B5", 6.0),
            ("B6", 74.0),
            ("C6", 75.0),
        ],
    );

    // Every sheet has its own arrays, also a copy.
    let mut wb = calculated();
    wb.copy_sheet("C", "Copy").unwrap();
    wb.set_cell_value("D", "A2", 50.0).unwrap();
    wb.calculate_all().unwrap();
    for sheet in ["C", "Copy"] {
        assert_eq!(
            wb.get_cell_value(sheet, "C3").unwrap(),
            CellValue::Number(100.0)
        );
    }
}

#[test]
fn a_dynamic_array_over_several_cells_keeps_its_cells() {
    let wb = workbook(&[
        array("A1", "A1:A3", "D!A1:A3*2"),
        number("A2", 5.0),
        ordinary("B1", "SUM(A1:A3)"),
    ]);
    let bytes = wb.save_to_buffer().unwrap();
    let part = "xl/worksheets/sheet2.xml";
    let xml = part_text(&bytes, part);
    let dynamic = xml.replace("<c r=\"A1\"", "<c r=\"A1\" cm=\"1\"");
    assert_ne!(dynamic, xml);
    let mut wb = Workbook::open_from_buffer(&with_part(&bytes, part, dynamic)).unwrap();
    wb.calculate_all().unwrap();
    assert_numbers(&wb, &[("A1", STORED), ("A2", 5.0), ("B1", STORED + 5.0)]);
    assert_eq!(shown(&wb, "A3"), CellValue::Empty);
}

/// Calculates 200 array formulas over `rows` rows each.
fn calculate_many_large_results(rows: u32) {
    let cells: Vec<_> = (1..=200)
        .map(|col| {
            let col = sheetkit_core::utils::cell_ref::column_number_to_name(col).unwrap();
            array(
                &format!("{col}1"),
                &format!("{col}1:{col}{rows}"),
                &format!("ROW(1:{rows})*2"),
            )
        })
        .collect();
    let mut wb = workbook(&cells);
    wb.calculate_all_with_limits(FormulaLimits::secure_default())
        .unwrap();
    for cell in ["A2", "GR2"] {
        assert_eq!(shown(&wb, cell), CellValue::Number(4.0));
    }
    let last = format!("GR{rows}");
    assert_eq!(shown(&wb, &last), CellValue::Number(f64::from(rows) * 2.0));
}

#[test]
fn many_results_live_until_they_are_written() {
    calculate_many_large_results(500);
}

/// Together more elements than the arrays of one formula may hold.
#[test]
#[ignore = "heavy: 5,000,000 cells"]
fn results_beyond_the_array_limit_of_one_formula_live_until_they_are_written() {
    support::heavy::require_heavy();
    calculate_many_large_results(25_000);
}

#[test]
fn every_cell_shows_what_excel_shows() {
    EXCEL.check("cases", 0.0);
    EXCEL.check("index_numbers", 0.0);
}

/// Gives a text that Excel cuts in the middle of a character. SheetKit has no value for
/// that, which only the evaluation finds.
const CUT: &str = "REPT(\"x\",32766)&\"\u{1F600}\"";

#[test]
fn a_formula_found_impossible_during_its_evaluation_keeps_its_cells() {
    let cut = format!("LEN({CUT})");
    let shared = |cell: &str, attributes: &str, text: &str| {
        let formula = format!("<f t=\"shared\" si=\"0\"{attributes}>{text}</f><v>7</v>");
        (cell.to_string(), formula)
    };
    let mut wb = workbook(&[
        ordinary("A1", "SUM(INDEX(B1:B9,D!A2))+1"),
        ordinary("A3", "SUM(B1:B9)"),
        ordinary("B2", &format!("{cut}+A5*0")),
        (
            "K4".to_string(),
            format!("<f>{}</f>", cut.replace('&', "&amp;")),
        ),
        ordinary("A5", "SUM(INDEX(B1:B9,D!A3*3))"),
        shared(
            "E1",
            " ref=\"E1:E2\"",
            &format!("LEN({})+D!A1*0", CUT.replace('&', "&amp;")),
        ),
        shared("E2", "", ""),
        ordinary("E3", "E1+E2"),
        array("G1", "G1:G3", &format!("D!A1:A3+{cut}")),
        number("G2", 20.0),
        number("G3", 30.0),
        ordinary("F1", "SUM(G1:G3)"),
        ordinary("F2", "INDEX(G1:G3,D!A3)"),
        array("I1", "I1", &format!("SUM(D!A1:A3*{cut})")),
        ordinary("I2", "I1+1"),
    ]);
    for (formula, expected) in [
        ("B2+1", STORED + 1.0),
        ("SUM(B1:B2)", STORED),
        ("E1+E2", 14.0),
        ("G3", 30.0),
        ("SUM(G1:G3)", STORED + 50.0),
        ("I2", STORED + 1.0),
    ] {
        assert_eq!(
            wb.evaluate_formula("C", formula).unwrap(),
            CellValue::Number(expected),
            "{formula}"
        );
    }
    wb.calculate_all().unwrap();
    assert_numbers(
        &wb,
        &[
            ("A1", STORED + 1.0),
            ("B2", STORED),
            ("A5", 0.0),
            ("E1", 7.0),
            ("E2", 7.0),
            ("E3", 14.0),
            ("F1", STORED + 50.0),
            ("F2", 30.0),
            ("G1", STORED),
            ("G2", 20.0),
            ("G3", 30.0),
            ("I1", STORED),
            ("I2", STORED + 1.0),
        ],
    );
    assert_eq!(shown(&wb, "K4"), error("#VALUE!"));
    assert_eq!(shown(&wb, "A3"), CellValue::Number(STORED));
    assert!(wb.evaluate_formula("C", CUT).is_err());
    assert!(wb.evaluate_formula_array("C", CUT).is_err());
}

#[test]
fn a_cycle_is_an_error_beside_a_formula_that_keeps_its_value() {
    let mut wb = workbook(&[
        ordinary("A1", CUT),
        ordinary("B1", "A1&B2"),
        ordinary("B2", "B1"),
    ]);
    assert!(matches!(
        wb.calculate_all(),
        Err(Error::CircularReference { .. })
    ));
}
