//! Defined names, structured references, and references to several sheets in
//! formulas, compared with results that were measured in Excel.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::formula::FormulaLimits;
use sheetkit_core::workbook::Workbook;

use support::excel::DataFile;
use support::package::{part_text, replaced_once, with_parts};

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "names_semantics.tsv",
    text: include_str!("data/excel/names_semantics.tsv"),
};

fn escaped(text: &str) -> String {
    text.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
}

fn result(workbook: &Workbook, sheet: &str, cell: &str) -> CellValue {
    match workbook.get_cell_value(sheet, cell).unwrap() {
        CellValue::Formula { result, .. } => result.map_or(CellValue::Empty, |result| *result),
        value => value,
    }
}

/// Names of every kind, tables, and sheets for references to several of them.
///
/// The formulas marked as kept keep their stored result, because SheetKit does not
/// know Excel's rule well enough, or because their names are unknown. The data file
/// gives the reason above each group.
#[test]
fn results_match_excel() {
    EXCEL.check("names", 1e-14);
}

#[test]
fn sheet_spans_and_tables_match_excel() {
    EXCEL.check("spans_and_tables", 1e-14);
}

#[test]
fn spellings_of_names_match_excel() {
    EXCEL.check("spelling", 1e-14);
}

#[test]
fn columns_with_special_names_match_excel() {
    EXCEL.check("odd_columns", 1e-14);
}

#[test]
fn names_of_sheet_spans_match_excel() {
    EXCEL.check("span_names", 1e-14);
}

#[test]
fn moved_references_match_excel() {
    EXCEL.check("moved", 1e-14);
}

/// Names of sheets, names in other letters, and names whose formulas take a range
/// where a function expects one value.
#[test]
fn names_in_ranges_of_values_match_excel() {
    EXCEL.check("other_workbook", 1e-14);
}

/// Results of SheetKit that are not Excel's, with the reason.
#[test]
fn known_differences_from_excel() {
    EXCEL.check("different", 1e-14);
}

/// Names and tables that the workbook does not have.
#[test]
fn unknown_names_keep_a_stored_result() {
    EXCEL.check("unknown", 1e-14);
    EXCEL.check_without_stored_results("unknown", 1e-14);
}
/// Opens `workbook` with the workbook names `names` added.
fn with_names(workbook: &Workbook, names: &[(&str, &str)]) -> Workbook {
    let bytes = workbook.save_to_buffer().unwrap();
    let names: String = names
        .iter()
        .map(|(name, text)| {
            format!(
                "<definedName name=\"{name}\">{}</definedName>",
                escaped(text)
            )
        })
        .collect();
    let book = "xl/workbook.xml";
    let xml = part_text(&bytes, book).replace(
        "</sheets>",
        &format!("</sheets><definedNames>{names}</definedNames>"),
    );
    Workbook::open_from_buffer(&with_parts(&bytes, &[(book, xml)])).unwrap()
}

fn formula(text: &str) -> CellValue {
    CellValue::Formula {
        expr: text.to_string(),
        result: None,
    }
}

/// SheetKit does not read other workbooks: a stored result stays, also inside IFERROR, and
/// without one the formula has no result.
#[test]
fn names_of_other_workbooks_keep_a_stored_result() {
    let formulas = [
        "IFERROR([1]!Rate,123)",
        "IFERROR('[1]D'!Rate,123)",
        "IFERROR([Book.xlsx]!Rate,123)",
        "IFERROR([1]Sheet1!A1,123)",
        "IFERROR(SUM([1]!Sales[Qty]),123)",
        "IFERROR(Other,123)",
        "IFERROR(Cell*2,123)",
        "IFERROR(SUM(Table),123)",
        "IFERROR(Chain,123)",
        "IFERROR(Other(1),123)",
    ];
    let names = [
        ("Other", "[1]!Rate"),
        ("Cell", "[1]Sheet1!$A$1"),
        ("Table", "[1]!Sales[Qty]"),
        ("Chain", "Other+1"),
    ];
    let mut book = Workbook::new();
    for (text, row) in formulas.iter().zip(1..) {
        let stored = CellValue::Formula {
            expr: text.to_string(),
            result: Some(Box::new(CellValue::Number(7.0))),
        };
        book.set_cell_value("Sheet1", &format!("A{row}"), stored)
            .unwrap();
        book.set_cell_value("Sheet1", &format!("B{row}"), formula(text))
            .unwrap();
    }
    let mut book = with_names(&book, &names);
    book.calculate_all().unwrap();
    for (text, row) in formulas.iter().zip(1..) {
        let kept = result(&book, "Sheet1", &format!("A{row}"));
        assert_eq!(kept, CellValue::Number(7.0), "{text}");
        let unknown = result(&book, "Sheet1", &format!("B{row}"));
        assert_eq!(unknown, CellValue::Error("#VALUE!".to_string()), "{text}");
        assert!(book.evaluate_formula("Sheet1", text).is_err(), "{text}");
    }
}

/// Excel refuses such a file, so that only another program can have written it.
#[test]
fn a_subtotal_with_a_space_before_its_arguments_is_left_out_of_another_one() {
    let mut book = Workbook::new();
    for (cell, value) in [
        ("A1", CellValue::Number(1.0)),
        ("A2", CellValue::Number(2.0)),
        ("A3", formula("SUBTOTAL(9,A1:A2)")),
        ("A4", formula("SUBTOTAL(9,A1:A3)")),
        ("A5", formula("AGGREGATE(9,0,A1:A3)")),
    ] {
        book.set_cell_value("Sheet1", cell, value).unwrap();
    }
    let part = "xl/worksheets/sheet1.xml";
    let bytes = book.save_to_buffer().unwrap();
    let bytes = replaced_once(&bytes, part, "(9,A1:A2)", " (9,A1:A2)");
    let mut book = Workbook::open_from_buffer(&bytes).unwrap();
    book.calculate_all().unwrap();
    for cell in ["A3", "A4", "A5"] {
        assert_eq!(
            result(&book, "Sheet1", cell),
            CellValue::Number(3.0),
            "{cell}"
        );
    }
}

#[test]
fn formulas_follow_the_cells_behind_names_and_sheet_spans() {
    let mut book = Workbook::new();
    for sheet in ["Jan", "Feb"] {
        book.new_sheet(sheet).unwrap();
        book.set_cell_value(sheet, "A1", formula("B1*2")).unwrap();
        book.set_cell_value(sheet, "B1", 5.0).unwrap();
    }
    for (cell, text) in [
        ("A1", "SUM(Jan:Feb!A1)"),
        ("A2", "Doubled+1"),
        ("A3", "SUM(Pair)"),
        ("A4", "SUM(Months)"),
    ] {
        book.set_cell_value("Sheet1", cell, formula(text)).unwrap();
    }
    let mut book = with_names(
        &book,
        &[
            ("Doubled", "Jan!$A$1*2"),
            ("Pair", "Sheet1!$A$1:$A$2"),
            ("Months", "Jan:Feb!$A$1"),
        ],
    );
    for b1 in [5.0, 7.0] {
        for sheet in ["Jan", "Feb"] {
            book.set_cell_value(sheet, "B1", b1).unwrap();
        }
        book.calculate_all().unwrap();
        for (cell, expected) in [
            ("A1", 4.0 * b1),
            ("A2", 4.0 * b1 + 1.0),
            ("A3", 8.0 * b1 + 1.0),
            ("A4", 4.0 * b1),
        ] {
            let expected = CellValue::Number(expected);
            assert_eq!(result(&book, "Sheet1", cell), expected, "{cell}");
        }
    }
    let read = |text: &str| book.evaluate_formula("Sheet1", text).unwrap();
    assert_eq!(read("SUM(Jan:Feb!A1)+Doubled"), CellValue::Number(56.0));
    assert_eq!(read("Nope"), CellValue::Error("#NAME?".to_string()));
    assert_eq!(read("IFERROR(Nope[Qty],3)"), CellValue::Number(3.0));
}

#[test]
fn a_formula_that_reads_itself_through_a_name_or_a_span_is_a_cycle() {
    for text in ["SUM(Jan:Feb!A1)", "Here+1", "SUM(Months)"] {
        let mut book = Workbook::new();
        for sheet in ["Jan", "Feb"] {
            book.new_sheet(sheet).unwrap();
        }
        book.set_cell_value("Feb", "A1", formula(text)).unwrap();
        let mut book = with_names(&book, &[("Here", "Feb!$A$1*1"), ("Months", "Jan:Feb!$A$1")]);
        assert!(book.calculate_all().is_err(), "{text}");
    }
}

#[test]
fn spans_over_many_sheets_stay_within_the_limits() {
    let mut book = Workbook::new();
    for index in 1..=200 {
        let sheet = format!("S{index}x");
        book.new_sheet(&sheet).unwrap();
        book.set_cell_value(&sheet, "A1", 1.0).unwrap();
    }
    let spans = vec!["S1x:S200x!A1"; 200].join(",");
    let text = format!("SUM({spans})");
    book.set_cell_value("Sheet1", "A1", formula(&text)).unwrap();
    book.calculate_all().unwrap();
    assert_eq!(result(&book, "Sheet1", "A1"), CellValue::Number(40_000.0));

    // Every sheet of every span counts.
    for limits in [
        FormulaLimits {
            operation_dependency_edges: 39_999,
            ..FormulaLimits::secure_default()
        },
        FormulaLimits {
            operation_range_cells: 39_999,
            ..FormulaLimits::secure_default()
        },
    ] {
        let error = book.calculate_all_with_limits(limits).unwrap_err();
        assert!(matches!(error, Error::ResourceLimitExceeded(_)), "{error}");
    }
}

/// A limit is an error also for a formula with a stored result, which stays in the cell.
#[test]
fn a_formula_that_names_make_too_large_is_an_error() {
    let mut book = Workbook::new();
    book.set_cell_value("Sheet1", "A1", formula("Grow0"))
        .unwrap();
    book.set_cell_value("Sheet1", "A2", formula("1+1")).unwrap();
    let names: Vec<(String, String)> = (0..40)
        .map(|index| {
            let next = index + 1;
            (format!("Grow{index}"), format!("Grow{next}+Grow{next}"))
        })
        .chain([("Grow40".to_string(), "1".to_string())])
        .collect();
    let names: Vec<_> = names
        .iter()
        .map(|(name, text)| (name.as_str(), text.as_str()))
        .collect();
    let mut without_result = with_names(&book, &names);
    let error = without_result.calculate_all().unwrap_err();
    assert!(matches!(error, Error::ResourceLimitExceeded(_)), "{error}");

    let bytes = without_result.save_to_buffer().unwrap();
    let sheet = "xl/worksheets/sheet1.xml";
    let xml = part_text(&bytes, sheet).replace("<f>Grow0</f>", "<f>Grow0</f><v>7</v>");
    let mut stored = Workbook::open_from_buffer(&with_parts(&bytes, &[(sheet, xml)])).unwrap();
    let error = stored.calculate_all().unwrap_err();
    assert!(matches!(error, Error::ResourceLimitExceeded(_)), "{error}");
    assert_eq!(result(&stored, "Sheet1", "A1"), CellValue::Number(7.0));
}
