//! References that reach the last row or column of the grid, through
//! structural edits and through the formula parser.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::formula::ast::{CellReference, Expr};
use sheetkit_core::formula::parser::parse_formula;
use sheetkit_core::hyperlink::HyperlinkType;
use sheetkit_core::workbook::Workbook;
use support::package::{part_text, with_part};

const SHEET: &str = "xl/worksheets/sheet1.xml";

/// Opens a workbook whose only sheet consists of the given worksheet children.
fn open_sheet(children: &str) -> Workbook {
    let bytes = Workbook::new().save_to_buffer().unwrap();
    let xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{children}</worksheet>"#
    );
    Workbook::open_from_buffer(&with_part(&bytes, SHEET, xml)).unwrap()
}

/// The first sheet's XML as saved.
fn saved_sheet(wb: &Workbook) -> String {
    part_text(&wb.save_to_buffer().unwrap(), SHEET)
}

fn formula(wb: &Workbook, sheet: &str, cell: &str) -> String {
    match wb.get_cell_value(sheet, cell).unwrap() {
        CellValue::Formula { expr, .. } => expr,
        other => panic!("expected formula at {sheet}!{cell}, got {other:?}"),
    }
}

#[test]
fn inserted_rows_leave_ranges_at_the_last_row() {
    let mut wb = open_sheet(concat!(
        r#"<sheetViews><sheetView workbookViewId="0">"#,
        r#"<selection activeCell="D1" sqref="D1:D1048576"/></sheetView></sheetViews>"#,
        r#"<sheetData><row r="1"><c r="A1"><f>SUM(A2:A1048576)</f></c></row></sheetData>"#,
        r#"<conditionalFormatting sqref="B1:B1048576"><cfRule type="expression" priority="1">"#,
        r#"<formula>B1&gt;1</formula></cfRule></conditionalFormatting>"#,
        r#"<dataValidations count="1"><dataValidation type="list" sqref="B2:B1048576">"#,
        r#"<formula1>$F$2:$F$1048576</formula1></dataValidation></dataValidations>"#,
    ));
    wb.set_defined_name("Data", "Sheet1!$A$2:$A$1048576", None, None)
        .unwrap();
    wb.new_sheet("Other").unwrap();
    wb.set_cell_formula(
        "Other",
        "A1",
        "SUM(Sheet1!$C$1048576:C$4)+COUNT(Sheet1!A1:XFD1048576)",
    )
    .unwrap();

    wb.insert_rows("Sheet1", 1, 3).unwrap();

    assert_eq!(formula(&wb, "Sheet1", "A4"), "SUM(A5:A1048576)");
    assert_eq!(
        formula(&wb, "Other", "A1"),
        "SUM(Sheet1!$C$1048576:C$7)+COUNT(Sheet1!A4:XFD1048576)"
    );
    assert_eq!(
        wb.get_defined_name("Data", None).unwrap().unwrap().value,
        "Sheet1!$A$5:$A$1048576"
    );
    let xml = saved_sheet(&wb);
    for expected in [
        r#"sqref="D4:D1048576""#,
        r#"sqref="B4:B1048576""#,
        r#"sqref="B5:B1048576""#,
        "<formula1>$F$5:$F$1048576</formula1>",
    ] {
        assert!(xml.contains(expected), "{expected} missing from {xml}");
    }
}

#[test]
fn inserted_columns_leave_ranges_at_the_last_column() {
    let mut wb = open_sheet(concat!(
        r#"<sheetViews><sheetView workbookViewId="0">"#,
        r#"<selection activeCell="A4" sqref="A4:XFD4"/></sheetView></sheetViews>"#,
        r#"<sheetData><row r="1"><c r="A1"><f>SUM(B1:XFD1)</f></c></row></sheetData>"#,
        r#"<autoFilter ref="A3:XFD9"/>"#,
        r#"<mergeCells count="1"><mergeCell ref="B2:XFD2"/></mergeCells>"#,
    ));

    wb.insert_cols("Sheet1", "A", 2).unwrap();

    assert_eq!(formula(&wb, "Sheet1", "C1"), "SUM(D1:XFD1)");
    let xml = saved_sheet(&wb);
    for expected in [r#"sqref="C4:XFD4""#, r#"ref="C3:XFD9""#, r#"ref="D2:XFD2""#] {
        assert!(xml.contains(expected), "{expected} missing from {xml}");
    }
}

#[test]
fn formula_references_pushed_off_the_grid_become_ref_errors() {
    let mut wb = Workbook::new();
    wb.new_sheet("Other").unwrap();
    wb.set_cell_formula(
        "Other",
        "A1",
        "Sheet1!$B$1048576+SUM(Sheet1!A1048575:C1048576)+SUM(Sheet1!A1048574:A1048575)+A1048576",
    )
    .unwrap();

    wb.insert_rows("Sheet1", 5, 2).unwrap();

    assert_eq!(
        formula(&wb, "Other", "A1"),
        "Sheet1!#REF!+SUM(Sheet1!#REF!)+SUM(Sheet1!A1048576:A1048576)+A1048576"
    );
}

#[test]
fn stored_data_pushed_off_the_grid_is_an_error() {
    let mut value = Workbook::new();
    value.set_cell_value("Sheet1", "A1048576", 1.0).unwrap();
    let mut link = Workbook::new();
    link.set_cell_hyperlink(
        "Sheet1",
        "B1048576",
        HyperlinkType::Internal("Sheet1!A1".into()),
        None,
        None,
    )
    .unwrap();
    let merge = open_sheet(
        r#"<sheetData/><mergeCells count="1"><mergeCell ref="A1048576:B1048576"/></mergeCells>"#,
    );
    for mut wb in [value, link, merge] {
        let before = saved_sheet(&wb);
        let error = wb.insert_rows("Sheet1", 1, 1).unwrap_err();
        assert!(
            matches!(error, Error::InvalidRowNumber(1_048_577)),
            "{error}"
        );
        assert_eq!(saved_sheet(&wb), before);
    }

    let mut wb = Workbook::new();
    wb.set_cell_value("Sheet1", "XFD1", 1.0).unwrap();
    let error = wb.insert_cols("Sheet1", "A", 1).unwrap_err();
    assert!(matches!(error, Error::InvalidColumnNumber(16_385)));
}

#[test]
fn duplicated_row_formulas_stay_on_the_grid() {
    let mut wb = Workbook::new();
    wb.set_cell_formula("Sheet1", "B1", "SUM(A2:A1048576)+SUM(A$2:A$1048576)")
        .unwrap();
    wb.set_cell_formula("Sheet1", "C1", "A1048576").unwrap();

    wb.duplicate_row("Sheet1", 1).unwrap();

    for cell in ["B1", "B2"] {
        assert_eq!(
            formula(&wb, "Sheet1", cell),
            "SUM(A3:A1048576)+SUM(A$3:A$1048576)"
        );
    }
    assert_eq!(formula(&wb, "Sheet1", "C1"), "#REF!");
    assert_eq!(formula(&wb, "Sheet1", "C2"), "#REF!");
}

#[test]
fn tokens_outside_the_grid_are_names() {
    let mut wb = Workbook::new();
    for token in [
        "Rate1",
        "TOTAL2024",
        "XFE1",
        "A0",
        "A1048577",
        "A99999999999",
        "Q1_total",
        "Q1.total",
        "Tax_Rate",
        "Sheet1!Rate1",
        "'Sheet1'!Rate1",
    ] {
        assert_eq!(
            parse_formula(token).unwrap(),
            Expr::Name(token.to_string()),
            "{token}"
        );
        assert_eq!(
            wb.evaluate_formula("Sheet1", &format!("A1*{token}"))
                .unwrap(),
            CellValue::Error("#NAME?".to_string()),
            "{token}"
        );
    }
    assert!(parse_formula("$A$0").is_err());
    // Not names either: a table and a sheet that the workbook does not have.
    for text in ["Table1[Qty]", "Sheet1:Sheet3!A1"] {
        assert_eq!(
            wb.evaluate_formula("Sheet1", text).unwrap(),
            CellValue::Error("#REF!".to_string()),
            "{text}"
        );
    }
    assert!(matches!(
        parse_formula("LOG10(1)").unwrap(),
        Expr::Function { .. }
    ));

    wb.set_cell_value("Sheet1", "A1", 2.0).unwrap();
    wb.set_cell_formula("Sheet1", "B1", "A1*Rate1").unwrap();
    wb.set_cell_formula("Sheet1", "B2", "A1+1").unwrap();
    wb.calculate_all().unwrap();
    match wb.get_cell_value("Sheet1", "B2").unwrap() {
        CellValue::Formula { result, .. } => {
            assert_eq!(result.as_deref(), Some(&CellValue::Number(3.0)));
        }
        other => panic!("expected formula, got {other:?}"),
    }
}

#[test]
fn the_parser_and_the_shifter_accept_the_same_references() {
    assert_eq!(
        parse_formula("Data.2024!$xfd$1048576").unwrap(),
        Expr::CellRef(CellReference {
            col: "XFD".to_string(),
            row: 1_048_576,
            abs_col: true,
            abs_row: true,
            sheet: Some("Data.2024".to_string()),
        })
    );

    let mut wb = Workbook::new();
    wb.new_sheet("Data.2024").unwrap();
    wb.set_cell_value("Data.2024", "A1", 5.0).unwrap();
    wb.set_cell_formula("Sheet1", "A1", "Data.2024!A1+SUM(Data.2024!A:A)")
        .unwrap();
    wb.insert_rows("Data.2024", 1, 1).unwrap();
    let shifted = formula(&wb, "Sheet1", "A1");
    assert_eq!(shifted, "Data.2024!A2+SUM(Data.2024!A:A)");
    assert_eq!(
        wb.evaluate_formula("Sheet1", &shifted).unwrap(),
        CellValue::Number(10.0)
    );
}

#[test]
fn number_literals_may_start_with_the_decimal_point() {
    let wb = Workbook::new();
    for (formula, expected) in [(".5+1", 1.5), ("-.25", -0.25), ("SUM(.5,1.5e1,.1E1)", 16.5)] {
        assert_eq!(
            wb.evaluate_formula("Sheet1", formula).unwrap(),
            CellValue::Number(expected),
            "{formula}"
        );
    }
    for formula in [".", "1+.", ".e5", "..5"] {
        assert!(parse_formula(formula).is_err(), "{formula}");
    }
}

/// A range operator joins a cell and a name. SheetKit does not calculate it.
#[test]
fn a_range_between_a_cell_and_a_name_keeps_its_result() {
    for (text, moved) in [("A1:Rate1", "A2:Rate1"), ("Rate1:A5", "Rate1:A6")] {
        assert!(parse_formula(text).is_ok(), "{text}");
        let mut wb = Workbook::new();
        // The workbook has no such name. Without a stored result that is an error.
        assert_eq!(
            wb.evaluate_formula("Sheet1", text).unwrap(),
            CellValue::Error("#NAME?".to_string()),
            "{text}"
        );
        let stored = |expr: &str| CellValue::Formula {
            expr: expr.to_string(),
            result: Some(Box::new(CellValue::Number(777.0))),
        };
        wb.set_cell_value("Sheet1", "C1", stored(text)).unwrap();
        wb.calculate_all().unwrap();
        assert_eq!(wb.get_cell_value("Sheet1", "C1").unwrap(), stored(text));
        wb.insert_rows("Sheet1", 1, 1).unwrap();
        assert_eq!(formula(&wb, "Sheet1", "C2"), moved);
    }
}
