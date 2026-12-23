//! Formulas of a caller are stored with the function names that Excel needs,
//! such as `_xlfn.IFS`, on every path that writes a formula. Which names those
//! are is tested in the module `stored_names`.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::conditional::{
    CfOperator, CfValueType, ConditionalFormatRule, ConditionalFormatType,
};
use sheetkit_core::validation::{DataValidationConfig, ValidationOperator, ValidationType};
use sheetkit_core::workbook::Workbook;
use support::package::{part_text, replaced_once};

const PLAIN: &str = "IFS(A1>0,XOR(TRUE,FALSE))";
const STORED: &str = "_xlfn.IFS(A1>0,_xlfn.XOR(TRUE,FALSE))";
/// [`STORED`] in XML.
const STORED_XML: &str = "_xlfn.IFS(A1&gt;0,_xlfn.XOR(TRUE,FALSE))";

fn formula(expr: &str) -> CellValue {
    CellValue::Formula {
        expr: expr.to_string(),
        result: None,
    }
}

fn text_of(value: CellValue) -> String {
    match value {
        CellValue::Formula { expr, .. } => expr,
        other => panic!("expected a formula, got {other:?}"),
    }
}

#[test]
fn every_cell_setter_stores_the_prefixed_name() {
    let mut wb = Workbook::new();
    let s = "Sheet1";
    wb.set_cell_value(s, "A1", 1.0).unwrap();
    wb.set_cell_formula(s, "B1", PLAIN).unwrap();
    wb.set_cell_value(s, "B2", formula(PLAIN)).unwrap();
    wb.set_cell_values(s, vec![("B3".to_string(), formula(PLAIN))])
        .unwrap();
    wb.set_sheet_data(s, vec![vec![formula(PLAIN)]], 4, 2)
        .unwrap();
    wb.set_row_values(s, 5, 2, vec![formula(PLAIN)]).unwrap();
    wb.fill_formula(s, "C1:C3", PLAIN).unwrap();
    for cell in ["B1", "B2", "B3", "B4", "B5", "C1"] {
        assert_eq!(
            text_of(wb.get_cell_value(s, cell).unwrap()),
            STORED,
            "{cell}"
        );
    }
    let filled = text_of(wb.get_cell_value(s, "C3").unwrap());
    assert_eq!(filled, STORED.replace("A1", "A3"));

    // Calculation knows both forms, and a second save changes nothing.
    wb.calculate_all().unwrap();
    assert_eq!(
        wb.evaluate_formula(s, "B1").unwrap(),
        wb.evaluate_formula(s, PLAIN).unwrap()
    );
    let saved = wb.save_to_buffer().unwrap();
    let xml = part_text(&saved, "xl/worksheets/sheet1.xml");
    assert_eq!(
        xml.matches(&format!("<f>{STORED_XML}</f>")).count(),
        6,
        "{xml}"
    );
    let reopened = Workbook::open_from_buffer(&saved).unwrap();
    assert_eq!(text_of(reopened.get_cell_value(s, "B1").unwrap()), STORED);
    let again = reopened.save_to_buffer().unwrap();
    assert_eq!(part_text(&again, "xl/worksheets/sheet1.xml"), xml);
}

#[test]
fn stream_writer_stores_the_prefixed_name() {
    let mut wb = Workbook::new();
    let mut writer = wb.new_stream_writer("Rows").unwrap();
    writer.write_row(1, &[formula(PLAIN)]).unwrap();
    writer.write_rows(2, &[vec![formula(PLAIN)]]).unwrap();
    wb.apply_stream_writer(writer).unwrap();
    let saved = wb.save_to_buffer().unwrap();
    let xml = part_text(&saved, "xl/worksheets/sheet2.xml");
    assert_eq!(
        xml.matches(&format!("<f>{STORED_XML}</f>")).count(),
        2,
        "{xml}"
    );
}

#[test]
fn names_validations_and_conditional_formats_store_the_prefixed_name() {
    let mut wb = Workbook::new();
    let s = "Sheet1";
    wb.set_defined_name("Global", PLAIN, None, None).unwrap();
    wb.set_defined_name("Local", PLAIN, Some(s), None).unwrap();
    // The value of a name that exists is replaced on another path.
    wb.set_defined_name("Local", "XOR(TRUE)", Some(s), None)
        .unwrap();
    let mut validation = DataValidationConfig::whole_number("D1", 1, 2);
    validation.validation_type = ValidationType::Decimal;
    validation.operator = Some(ValidationOperator::Between);
    validation.formula1 = Some(PLAIN.to_string());
    validation.formula2 = Some("XOR(TRUE)".to_string());
    wb.add_data_validation(s, &validation).unwrap();
    let threshold = || Some(PLAIN.to_string());
    let rules = [
        ConditionalFormatType::Expression {
            formula: PLAIN.to_string(),
        },
        ConditionalFormatType::CellIs {
            operator: CfOperator::Between,
            formula: PLAIN.to_string(),
            formula2: Some("XOR(TRUE)".to_string()),
        },
        ConditionalFormatType::ColorScale {
            min_type: CfValueType::Formula,
            min_value: threshold(),
            min_color: "FF0000".to_string(),
            mid_type: None,
            mid_value: None,
            mid_color: None,
            max_type: CfValueType::Max,
            max_value: None,
            max_color: "00FF00".to_string(),
        },
        ConditionalFormatType::DataBar {
            min_type: CfValueType::Min,
            min_value: None,
            max_type: CfValueType::Formula,
            max_value: threshold(),
            color: "0000FF".to_string(),
            show_value: true,
        },
    ]
    .map(|rule_type| ConditionalFormatRule {
        rule_type,
        format: None,
        priority: None,
        stop_if_true: false,
    });
    wb.set_conditional_format(s, "E1:E3", &rules).unwrap();

    let saved = wb.save_to_buffer().unwrap();
    let workbook = part_text(&saved, "xl/workbook.xml");
    assert_eq!(workbook.matches(STORED_XML).count(), 1, "{workbook}");
    assert!(workbook.contains(">_xlfn.XOR(TRUE)<"), "{workbook}");
    let sheet = part_text(&saved, "xl/worksheets/sheet1.xml");
    // One validation formula and four rules.
    assert_eq!(sheet.matches(STORED_XML).count(), 5, "{sheet}");
    assert_eq!(sheet.matches("_xlfn.XOR(TRUE)<").count(), 2, "{sheet}");
}

/// The text of a formula in a file is only replaced by setting its cell.
#[test]
fn a_plain_name_in_a_file_is_not_rewritten() {
    let mut wb = Workbook::new();
    let s = "Sheet1";
    wb.set_cell_value(s, "A1", 1.0).unwrap();
    wb.set_cell_formula(s, "B1", "XOR(TRUE)").unwrap();
    let saved = wb.save_to_buffer().unwrap();
    let path = "xl/worksheets/sheet1.xml";
    let plain = replaced_once(&saved, path, "_xlfn.XOR(TRUE)", "XOR(TRUE)");

    let mut wb = Workbook::open_from_buffer(&plain).unwrap();
    assert_eq!(text_of(wb.get_cell_value(s, "B1").unwrap()), "XOR(TRUE)");
    let unchanged = wb.save_to_buffer().unwrap();
    assert_eq!(part_text(&unchanged, path), part_text(&plain, path));
    // A change elsewhere in the sheet keeps it as well.
    wb.set_cell_value(s, "A2", 2.0).unwrap();
    assert!(part_text(&wb.save_to_buffer().unwrap(), path).contains("<f>XOR(TRUE)</f>"));
    wb.set_cell_formula(s, "B1", "XOR(TRUE)").unwrap();
    assert!(part_text(&wb.save_to_buffer().unwrap(), path).contains("<f>_xlfn.XOR(TRUE)</f>"));
}
