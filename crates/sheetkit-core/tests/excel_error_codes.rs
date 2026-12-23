//! The error codes that a file gets for error values, on every way to write a cell.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Result;
use sheetkit_core::raw_transfer_write::cells_to_raw_buffer;
use sheetkit_core::workbook::Workbook;

use support::package::{part_text, with_part};

const SHEET: &str = "Sheet1";
const PART: &str = "xl/worksheets/sheet1.xml";

/// Error values with what a file stores for them. Excel 16.118 opens a file with a cell
/// of the first nine codes, and refuses it with one of the others.
const CODES: [(&str, &str); 16] = [
    ("#NULL!", "#NULL!"),
    ("#DIV/0!", "#DIV/0!"),
    ("#VALUE!", "#VALUE!"),
    ("#REF!", "#REF!"),
    ("#NAME?", "#NAME?"),
    ("#NUM!", "#NUM!"),
    ("#N/A", "#N/A"),
    // Excel saves it as #N/A.
    ("#GETTING_DATA", "#GETTING_DATA"),
    ("#BUSY!", "#BUSY!"),
    ("#CALC!", "#VALUE!"),
    ("#SPILL!", "#VALUE!"),
    ("#FIELD!", "#VALUE!"),
    ("#BLOCKED!", "#VALUE!"),
    ("#UNKNOWN!", "#VALUE!"),
    ("#CONNECT!", "#VALUE!"),
    ("#PYTHON!", "#VALUE!"),
];

/// A way to write a value into A1.
type Write = fn(&mut Workbook, CellValue) -> Result<()>;

const WRITES: [(&str, Write); 4] = [
    ("set_cell_value", |workbook, value| {
        workbook.set_cell_value(SHEET, "A1", value)
    }),
    ("set_cell_values", |workbook, value| {
        workbook.set_cell_values(SHEET, vec![("A1".to_string(), value)])
    }),
    ("set_row_values", |workbook, value| {
        workbook.set_row_values(SHEET, 1, 1, vec![value])
    }),
    ("set_sheet_data", |workbook, value| {
        workbook.set_sheet_data(SHEET, vec![vec![value]], 1, 1)
    }),
];

fn write_buffer(workbook: &mut Workbook, value: CellValue) -> Result<()> {
    let buffer = cells_to_raw_buffer(&[(1, vec![(1, value)])])?;
    workbook.set_sheet_data_buffer(SHEET, &buffer, "A1")
}

fn cached(code: &str) -> CellValue {
    CellValue::Formula {
        expr: "B1+1".to_string(),
        result: Some(Box::new(CellValue::Error(code.to_string()))),
    }
}

/// The type and the value of the only cell of the sheet part `xml`.
fn stored(xml: &str) -> (&str, &str) {
    let between = |start: &str, end: &str| {
        let from = xml.find(start).unwrap() + start.len();
        let length = xml[from..].find(end).unwrap();
        &xml[from..from + length]
    };
    assert_eq!(xml.matches("<c ").count(), 1, "{xml}");
    (between(" t=\"", "\""), between("<v>", "</v>"))
}

#[test]
fn every_write_stores_a_code_that_excel_opens() {
    for (code, expected) in CODES {
        let value = CellValue::Error(code.to_string());
        let writes = WRITES
            .iter()
            .flat_map(|&(name, write)| [(name, write, value.clone()), (name, write, cached(code))])
            .chain([(
                "set_sheet_data_buffer",
                write_buffer as Write,
                value.clone(),
            )]);
        for (name, write, value) in writes {
            let mut workbook = Workbook::new();
            write(&mut workbook, value).unwrap();
            let bytes = workbook.save_to_buffer().unwrap();
            let xml = part_text(&bytes, PART);
            assert_eq!(stored(&xml), ("e", expected), "{name} of {code}");
        }
    }
}

#[test]
fn a_streamed_row_stores_a_code_that_excel_opens() {
    for (code, expected) in CODES {
        for value in [CellValue::Error(code.to_string()), cached(code)] {
            let mut workbook = Workbook::new();
            let mut writer = workbook.new_stream_writer("Streamed").unwrap();
            writer.write_row(1, &[value]).unwrap();
            workbook.apply_stream_writer(writer).unwrap();
            let bytes = workbook.save_to_buffer().unwrap();
            let xml = part_text(&bytes, "xl/worksheets/sheet2.xml");
            assert_eq!(stored(&xml), ("e", expected), "{code}");
        }
    }
}

#[test]
fn a_text_that_is_no_error_code_is_refused() {
    let value = CellValue::Error("#CALC".to_string());
    for (name, write) in WRITES {
        let mut workbook = Workbook::new();
        let error = write(&mut workbook, value.clone()).unwrap_err();
        assert_eq!(
            error.to_string(),
            "invalid argument: error cell value must be an Excel error token such as #N/A or #DIV/0!",
            "{name}"
        );
    }
}

#[test]
fn an_evaluated_formula_returns_the_code_itself() {
    let workbook = Workbook::new();
    let formula = "FILTER({1,2},{FALSE,FALSE})";
    let expected = CellValue::Error("#CALC!".to_string());
    assert_eq!(workbook.evaluate_formula(SHEET, formula).unwrap(), expected);
    let elements = workbook.evaluate_formula_array(SHEET, formula).unwrap();
    assert_eq!(elements, [[expected]]);
}

/// A cell that nobody writes keeps its code, also when its sheet is written again. Its
/// value can be written back.
#[test]
fn a_cell_of_an_opened_file_stays_as_it_is() {
    let mut source = Workbook::new();
    source
        .set_cell_value(SHEET, "A1", CellValue::Error("#N/A".to_string()))
        .unwrap();
    let bytes = source.save_to_buffer().unwrap();
    let xml = part_text(&bytes, PART).replace("#N/A", "#CALC!");
    let mut workbook = Workbook::open_from_buffer(&with_part(&bytes, PART, xml)).unwrap();
    let value = workbook.get_cell_value(SHEET, "A1").unwrap();
    assert_eq!(value, CellValue::Error("#CALC!".to_string()));
    workbook.set_row_height(SHEET, 1, 20.0).unwrap();
    let saved = workbook.save_to_buffer().unwrap();
    assert_eq!(stored(&part_text(&saved, PART)), ("e", "#CALC!"));

    workbook.set_cell_value(SHEET, "A1", value).unwrap();
    let saved = workbook.save_to_buffer().unwrap();
    assert_eq!(stored(&part_text(&saved, PART)), ("e", "#VALUE!"));
}
