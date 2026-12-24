//! Dates in workbooks that use the 1904 date system.
//!
//! The API reports and accepts dates as 1900 serials in every workbook. A
//! 1904 workbook stores the serial 1,462 days lower, and formulas and number
//! formats work on what it stores.

mod support;

use sheetkit_core::cell::{date_to_serial, CellValue, DateSystem};
use sheetkit_core::pivot::{AggregateFunction, PivotDataField, PivotField, PivotTableConfig};
use sheetkit_core::raw_transfer::{
    sheet_formula_cells, sheet_to_raw_buffer_with_date_styles_and_options,
};
use sheetkit_core::raw_transfer_v2::sheet_to_raw_buffer_v2_with_date_styles_and_options;
use sheetkit_core::raw_transfer_write::raw_buffer_to_cells;
use sheetkit_core::stream::StreamWriter;
use sheetkit_core::stream_reader::{SheetStreamReader, StreamRow};
use sheetkit_core::style::{NumFmtStyle, Style};
use sheetkit_core::traversal::TraversalOptions;
use sheetkit_core::workbook::{DateInterpretation, OpenOptions, ReadMode, Workbook};

use support::package::{part_text, with_part};

const SHEET: &str = "Sheet1";
const SHEET_PATH: &str = "xl/worksheets/sheet1.xml";
/// 2020-01-01 in the 1904 system.
const STORED_2020: f64 = 42_369.0;
const MODES: [ReadMode; 3] = [ReadMode::Eager, ReadMode::Lazy, ReadMode::Stream];
/// Number formats of the styles 1 to 3 of every test workbook.
const FORMATS: [&str; 3] = ["yyyy-mm-dd", "[h]:mm", "h:mm"];

/// The 1900 serial of a date.
fn api(year: i16, month: i8, day: i8) -> f64 {
    date_to_serial(jiff::civil::date(year, month, day))
}

/// A package whose first sheet holds `rows`, in the 1904 system if `date1904`.
fn package(rows: &str, date1904: bool) -> Vec<u8> {
    let mut workbook = Workbook::new();
    for (index, format) in (1..).zip(FORMATS) {
        let style = Style {
            num_fmt: Some(NumFmtStyle::Custom(format.to_string())),
            ..Style::default()
        };
        assert_eq!(workbook.add_style(&style).unwrap(), index);
    }
    let saved = workbook.save_to_buffer().unwrap();
    let sheet = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
         <worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\
         <sheetData>{rows}</sheetData></worksheet>"
    );
    let saved = with_part(&saved, SHEET_PATH, sheet);
    if !date1904 {
        return saved;
    }
    let xml = part_text(&saved, "xl/workbook.xml");
    let dated = xml.replacen("<workbookPr ", "<workbookPr date1904=\"1\" ", 1);
    assert_ne!(dated, xml);
    with_part(&saved, "xl/workbook.xml", dated)
}

fn open(rows: &str) -> Workbook {
    let workbook = Workbook::open_from_buffer(&package(rows, true)).unwrap();
    assert_eq!(workbook.date_system(), DateSystem::V1904);
    workbook
}

fn value(workbook: &Workbook, cell: &str) -> CellValue {
    workbook.get_cell_value(SHEET, cell).unwrap()
}

fn formatted(workbook: &Workbook, cell: &str) -> String {
    workbook.get_cell_formatted_value(SHEET, cell).unwrap()
}

fn evaluate(workbook: &Workbook, formula: &str) -> CellValue {
    workbook.evaluate_formula(SHEET, formula).unwrap()
}

fn text(value: &str) -> CellValue {
    CellValue::String(value.to_string())
}

fn number(value: f64) -> CellValue {
    CellValue::Number(value)
}

fn error(code: &str) -> CellValue {
    CellValue::Error(code.to_string())
}

fn formula(expr: &str, result: CellValue) -> CellValue {
    CellValue::Formula {
        expr: expr.to_string(),
        result: Some(Box::new(result)),
    }
}

/// The `<c>` element of `cell` in the saved first sheet, without its end tag.
fn stored_cell(workbook: &mut Workbook, cell: &str) -> String {
    let xml = part_text(&workbook.save_to_buffer().unwrap(), SHEET_PATH);
    let start = xml.find(&format!("<c r=\"{cell}\"")).expect(cell);
    let end = start + xml[start..].find("</c>").expect("closed cell");
    xml[start..end].to_string()
}

const MIXED_ROW: &str = "<row r=\"1\">\
    <c r=\"A1\" s=\"1\"><v>42369</v></c>\
    <c r=\"B1\"><v>42369</v></c>\
    <c r=\"C1\" t=\"d\"><v>2020-01-01</v></c>\
    <c r=\"D1\" t=\"d\"><v>42369.5</v></c>\
    <c r=\"E1\" s=\"1\"><f>A1+0</f><v>42369</v></c>\
    <c r=\"F1\" s=\"1\"><v>0</v></c>\
    <c r=\"G1\"><f>B1+0</f><v>42369</v></c>\
    <c r=\"H1\" t=\"d\"><f>B1+0</f><v>2020-01-01T12:00:00</v></c></row>";

/// The values of [`MIXED_ROW`] in columns A to H.
fn mixed_values() -> Vec<(u32, CellValue)> {
    let date = api(2020, 1, 1);
    let values = [
        CellValue::Date(date),
        CellValue::Number(STORED_2020),
        CellValue::Date(date),
        CellValue::Date(date + 0.5),
        formula("A1+0", CellValue::Date(date)),
        CellValue::Date(api(1904, 1, 1)),
        formula("B1+0", CellValue::Number(STORED_2020)),
        formula("B1+0", CellValue::Date(date + 0.5)),
    ];
    (1..).zip(values).collect()
}

#[test]
fn every_reader_returns_1900_serials_and_leaves_numbers_alone() {
    let expected = mixed_values();
    for mode in MODES {
        let options = OpenOptions::new().read_mode(mode);
        let workbook =
            Workbook::open_from_buffer_with_options(&package(MIXED_ROW, true), &options).unwrap();
        for (column, expected) in ('A'..='H').zip(&expected) {
            let actual = value(&workbook, &format!("{column}1"));
            assert_eq!(actual, expected.1, "{mode:?} {column}1");
        }

        let rows = workbook.get_rows(SHEET).unwrap();
        assert_eq!(rows, [(1, expected.clone())], "{mode:?}");
        let columns = workbook.get_cols(SHEET).unwrap();
        let columns: Vec<_> = (1..)
            .zip(columns)
            .map(|(index, (_, cells))| (index, cells[0].1.clone()))
            .collect();
        assert_eq!(columns, expected, "{mode:?}");

        let streamed = [StreamRow {
            row_number: 1,
            cells: expected.clone(),
        }];
        let mut reader = workbook.open_sheet_reader(SHEET).unwrap();
        assert_eq!(reader.next_batch(10).unwrap(), streamed, "{mode:?}");
        let mut reader = workbook.open_sheet_reader_owned(SHEET).unwrap();
        assert_eq!(reader.next_batch(10).unwrap(), streamed, "{mode:?}");
    }
}

#[test]
fn row_buffers_carry_1900_serials() {
    let workbook = open(MIXED_ROW);
    let sheet = workbook.worksheet_xml_ref(SHEET).unwrap();
    let sst = workbook.sst_ref();
    let styles = workbook.transfer_date_style_lookup();
    let options = TraversalOptions::default().with_date_system(workbook.date_system());
    let expected = mixed_values();
    // Buffers leave cached results out.
    let without_results: Vec<_> = expected
        .iter()
        .cloned()
        .map(|(column, value)| match value {
            CellValue::Formula { expr, .. } => (column, CellValue::Formula { expr, result: None }),
            value => (column, value),
        })
        .collect();

    let first =
        sheet_to_raw_buffer_with_date_styles_and_options(sheet, sst, &styles, options).unwrap();
    let second =
        sheet_to_raw_buffer_v2_with_date_styles_and_options(sheet, sst, &styles, options).unwrap();
    for buffer in [&first, &second] {
        let cells = raw_buffer_to_cells(buffer).unwrap();
        assert_eq!(cells, [(1, without_results.clone())]);
    }
    let formulas: Vec<_> = sheet_formula_cells(sheet, sst, &styles, options, 0)
        .unwrap()
        .into_iter()
        .map(|cell| (cell.col, cell.value))
        .collect();
    let expected: Vec<_> = expected
        .into_iter()
        .filter(|(_, value)| matches!(value, CellValue::Formula { .. }))
        .collect();
    assert_eq!(formulas, expected);

    // Writing a buffer stores the serials it was read from.
    let mut target = open("");
    target.set_sheet_data_buffer(SHEET, &first, "A1").unwrap();
    assert!(stored_cell(&mut target, "A1").ends_with("<v>42369</v>"));
    assert!(stored_cell(&mut target, "B1").ends_with("<v>42369</v>"));
}

#[test]
fn a_standalone_stream_reader_uses_the_system_it_is_given() {
    let workbook = Workbook::new();
    let xml = part_text(&package(MIXED_ROW, true), SHEET_PATH);
    let reader = || {
        SheetStreamReader::new(xml.as_bytes(), workbook.sst_ref())
            .date_promotion(DateInterpretation::NumFmt, vec![false, true])
    };
    let rows = reader().next_batch(1).unwrap();
    assert_eq!(rows[0].cells[0].1, CellValue::Date(STORED_2020));
    let rows = reader()
        .date_system(DateSystem::V1904)
        .next_batch(1)
        .unwrap();
    assert_eq!(rows[0].cells, mixed_values());
}

/// Results measured in Excel 16.118 for Mac.
#[test]
fn negative_dates_keep_their_sign_and_their_serial() {
    let workbook = open(
        "<row r=\"1\"><c r=\"A1\" s=\"3\"><v>-0.0000001</v></c>\
         <c r=\"B1\" s=\"1\"><v>-0.000000001</v></c></row>",
    );
    assert_eq!(formatted(&workbook, "A1"), "-0:00");
    assert_eq!(formatted(&workbook, "B1"), "-1904-01-01");
    for (expr, expected) in [
        ("TEXT(-1E-9,\"[s].000\")", "-0.000"),
        ("TEXT(-1E-9,\"[h]:mm\")", "-0:00"),
        ("TEXT(-1E-9,\"h:mm\")", "-0:00"),
        ("TEXT(-1E-9,\"yyyy-mm-dd\")", "-1904-01-01"),
        ("TEXT(-0.0001/86400,\"ss.0\")", "-00.0"),
        ("TEXT(-1E-9,\"0.00\")", "0.00"),
        ("TEXT(2957003,\"yyyy\")", "9999"),
    ] {
        let text = CellValue::String(expected.to_string());
        assert_eq!(evaluate(&workbook, expr), text, "{expr}");
    }
    for (expr, expected) in [
        ("EDATE(0,-1)+0", -31.0),
        ("EDATE(10,-1)+0", -21.0),
        ("EDATE(0,-24)+0", -730.0),
        ("EOMONTH(0,-1)+0", -1.0),
        ("EOMONTH(31,-2)+0", -1.0),
        ("WORKDAY(1,-1)+0", 0.0),
    ] {
        assert_eq!(
            evaluate(&workbook, expr),
            CellValue::Number(expected),
            "{expr}"
        );
    }
    for expr in [
        "EDATE(-1,0)",
        "DATE(1904,1,0)",
        "DATE(1904,0,1)",
        "WORKDAY(3,-9)",
    ] {
        let error = CellValue::Error("#NUM!".to_string());
        assert_eq!(evaluate(&workbook, expr), error, "{expr}");
    }
    let error = CellValue::Error("#VALUE!".to_string());
    assert_eq!(evaluate(&workbook, "TEXT(2957004,\"yyyy\")"), error);
}

/// Results measured in Excel 16.118 for Mac.
#[test]
fn date_parts_need_a_serial_of_the_date_system() {
    let last_day = [
        ("YEAR", 9999.0),
        ("MONTH", 12.0),
        ("DAY", 31.0),
        ("HOUR", 12.0),
        ("MINUTE", 0.0),
        ("SECOND", 0.0),
        ("WEEKDAY", 6.0),
        ("WEEKNUM", 53.0),
    ];
    let num_error = CellValue::Error("#NUM!".to_string());
    let no_date = CellValue::Error("#VALUE!".to_string());
    for (workbook, end) in [(Workbook::new(), 2_958_466), (open(""), 2_957_004)] {
        for (function, part) in last_day {
            let result = |serial: &str| evaluate(&workbook, &format!("{function}({serial})"));
            let last = format!("{}.5", end - 1);
            assert_eq!(result(&last), CellValue::Number(part), "{function}({last})");
            // Rounded to the second, this is midnight after the last day.
            let past_end = format!("{}.9999999", end - 1);
            for serial in ["-1", "-0.5", "\"-1\"", "1E300", &end.to_string()] {
                assert_eq!(result(serial), num_error, "{function}({serial})");
            }
            // WEEKNUM cuts the time off.
            let expected = match function {
                "WEEKNUM" => CellValue::Number(part),
                _ => num_error.clone(),
            };
            assert_eq!(result(&past_end), expected, "{function}({past_end})");
            assert_eq!(result("\"x\""), no_date, "{function}");
        }
    }
    let workbook = open("");
    assert_eq!(
        evaluate(&workbook, "DAY(0.9999999)"),
        CellValue::Number(2.0)
    );
    assert_eq!(evaluate(&workbook, "DATEVALUE(\"1900-02-29\")"), no_date);
}

#[test]
fn formatted_values_show_the_stored_date() {
    let workbook = open(
        "<row r=\"1\"><c r=\"A1\" s=\"1\"><v>42369</v></c>\
         <c r=\"B1\" t=\"d\"><v>2020-01-01T12:00:00</v></c>\
         <c r=\"C1\" s=\"1\" t=\"d\"><v>2020-01-01</v></c>\
         <c r=\"D1\" s=\"1\"><v>0</v></c>\
         <c r=\"E1\" s=\"1\"><v>60</v></c>\
         <c r=\"F1\" s=\"2\"><v>1.5</v></c>\
         <c r=\"G1\" s=\"3\"><v>-0.0625</v></c>\
         <c r=\"H1\" s=\"2\"><v>-1.5</v></c>\
         <c r=\"I1\" s=\"1\"><v>2957003</v></c>\
         <c r=\"J1\" s=\"1\"><v>-1</v></c></row>",
    );
    for (cell, expected) in [
        ("A1", "2020-01-01"),
        ("B1", "2020-01-01 12:00:00"),
        ("C1", "2020-01-01"),
        ("D1", "1904-01-01"),
        ("E1", "1904-03-01"),
        ("F1", "36:00"),
        ("G1", "-1:30"),
        ("H1", "-36:00"),
        ("I1", "9999-12-31"),
        ("J1", "-1904-01-02"),
    ] {
        assert_eq!(formatted(&workbook, cell), expected, "{cell}");
    }

    // Without date promotion the value is the stored number, and its text
    // still shows the same date.
    let options = OpenOptions::new().date_interpretation(DateInterpretation::CellType);
    let workbook =
        Workbook::open_from_buffer_with_options(&package(MIXED_ROW, true), &options).unwrap();
    assert_eq!(value(&workbook, "A1"), CellValue::Number(STORED_2020));
    assert_eq!(formatted(&workbook, "A1"), "2020-01-01");
}

#[test]
fn written_dates_are_stored_in_the_system_of_the_workbook() {
    let mut workbook = open("");
    let date = CellValue::Date(api(2020, 1, 1));
    // Before 1904 the system has no date, only a negative serial.
    let before = CellValue::Date(api(1903, 12, 31));
    // Stored serial 60 is 1904-03-01, not the missing day of the 1900 system.
    let sixty = CellValue::Date(api(1904, 3, 1));
    let batch = vec![("B1".to_string(), date.clone())];
    workbook.set_cell_values(SHEET, batch).unwrap();
    for (cell, value) in [
        ("A1", date.clone()),
        ("C1", CellValue::Number(STORED_2020)),
        ("D1", formula("TODAY()", date.clone())),
        ("E1", before.clone()),
        ("F1", formula("E1", before.clone())),
        ("G1", formula("A1", sixty.clone())),
    ] {
        workbook.set_cell_value(SHEET, cell, value).unwrap();
    }

    for (cell, stored) in [
        ("A1", "<v>42369</v>"),
        ("B1", "<v>42369</v>"),
        ("C1", "<v>42369</v>"),
        ("D1", "<v>2020-01-01T00:00:00</v>"),
        ("E1", "<v>-1</v>"),
        ("F1", "<v>-1</v>"),
        ("G1", "<v>1904-03-01T00:00:00</v>"),
    ] {
        let xml = stored_cell(&mut workbook, cell);
        assert!(xml.ends_with(stored), "{cell}: {xml}");
    }
    let reopened = Workbook::open_from_buffer(&workbook.save_to_buffer().unwrap()).unwrap();
    assert_eq!(value(&reopened, "A1"), date);
    assert_eq!(value(&reopened, "C1"), CellValue::Number(STORED_2020));
    assert_eq!(value(&reopened, "D1"), formula("TODAY()", date));
    assert_eq!(value(&reopened, "E1"), before);
    assert_eq!(value(&reopened, "G1"), formula("A1", sixty));
}

#[test]
fn streamed_dates_are_stored_in_the_system_of_the_workbook() {
    let dates = [
        api(2020, 1, 1) + 0.5,
        api(1904, 1, 1),
        api(1904, 3, 1),
        api(1903, 12, 31),
        60.0,
    ];
    let mut workbook = open("");
    let mut writer = workbook.new_stream_writer("Streamed").unwrap();
    for (row, date) in (1..).zip(dates) {
        let date = CellValue::Date(date);
        let values = [date.clone(), formula("A1", date)];
        writer.write_row_with_style(row, &values, 1).unwrap();
    }
    workbook.apply_stream_writer(writer).unwrap();
    let saved = workbook.save_to_buffer().unwrap();
    let xml = part_text(&saved, "xl/worksheets/sheet2.xml");
    for stored in [
        "<v>2020-01-01T12:00:00</v>",
        "<v>1904-01-01T00:00:00</v>",
        "<v>1904-03-01T00:00:00</v>",
        "<v>-1</v>",
        "<v>-1402</v>",
    ] {
        assert_eq!(xml.matches(stored).count(), 2, "{stored} in {xml}");
    }
    let reopened = Workbook::open_from_buffer(&saved).unwrap();
    for (row, date) in (1..).zip(dates) {
        let date = CellValue::Date(date);
        let cell = |column| {
            reopened
                .get_cell_value("Streamed", &format!("{column}{row}"))
                .unwrap()
        };
        assert_eq!(cell("A"), date);
        assert_eq!(cell("B"), formula("A1", date));
    }

    // A writer made on its own does not know the workbook.
    let mut writer = StreamWriter::new("Alone");
    writer.write_row(1, &[CellValue::Date(60.0)]).unwrap();
    workbook.apply_stream_writer(writer).unwrap();
    let saved = workbook.save_to_buffer().unwrap();
    let xml = part_text(&saved, "xl/worksheets/sheet3.xml");
    assert!(xml.contains("<v>60</v>"), "{xml}");
}

#[test]
fn formulas_calculate_with_stored_serials() {
    let workbook = open(MIXED_ROW);
    let number = CellValue::Number;
    let logical = CellValue::Bool;
    for (expr, expected) in [
        ("A1+0", number(STORED_2020)),
        ("C1+0", number(STORED_2020)),
        ("A1=B1", logical(true)),
        ("D1-A1", number(0.5)),
        ("YEAR(A1)", number(2020.0)),
        ("YEAR(B1)", number(2020.0)),
        ("MONTH(0)", number(1.0)),
        ("DAY(60)", number(1.0)),
        ("YEAR(-1)", error("#NUM!")),
        ("YEAR(2957003)", number(9999.0)),
        ("YEAR(2957004)", error("#NUM!")),
        ("HOUR(0.5)", number(12.0)),
        ("MINUTE(D1+0.03125)", number(45.0)),
        ("SECOND(A1)", number(0.0)),
        ("WEEKDAY(0)", number(6.0)),
        ("WEEKDAY(A1)", number(4.0)),
        ("WEEKNUM(A1+31)", number(5.0)),
        ("DATEVALUE(\"2020-01-01\")+0", number(STORED_2020)),
        ("DATEVALUE(\"1903-12-31\")", error("#VALUE!")),
        ("DATE(2020,1,1)+0", number(STORED_2020)),
        ("DATE(4,1,1)+0", number(0.0)),
        ("DATE(1903,12,31)", error("#NUM!")),
        ("DATE(9999,12,31)+0", number(2_957_003.0)),
        ("EDATE(A1,1)-A1", number(31.0)),
        ("EDATE(0,1)+0", number(31.0)),
        ("EDATE(0,-1)+0", number(-31.0)),
        ("EDATE(59,0)+0", number(59.0)),
        ("EDATE(60,1)+0", number(91.0)),
        ("EOMONTH(A1,0)-A1", number(30.0)),
        ("EOMONTH(0,1)+0", number(59.0)),
        ("DATEDIF(A1,\"2021-03-05\",\"D\")", number(429.0)),
        ("DATEDIF(0,A1,\"Y\")", number(116.0)),
        ("NETWORKDAYS(A1,\"2020-01-10\",A1)", number(7.0)),
        ("WORKDAY(A1,3)-A1", number(5.0)),
        ("WORKDAY(A1,1,A1+1)-A1", number(2.0)),
        ("WORKDAY(0,1)+0", number(3.0)),
        ("WORKDAY(3,-1)+0", number(0.0)),
        ("WORKDAY(0,-1)", error("#NUM!")),
        ("WORKDAY(A1,0)=A1", logical(true)),
        ("TODAY()-DATE(YEAR(TODAY()),1,1)<366", logical(true)),
        ("YEAR(NOW())=YEAR(TODAY())", logical(true)),
        ("YEAR(TODAY())>2024", logical(true)),
        ("TEXT(A1,\"yyyy-mm-dd\")", text("2020-01-01")),
        ("TEXT(-0.0625,\"h:mm\")", text("-1:30")),
        ("COUNTIF(A1:B1,\"2020-01-01\")", number(2.0)),
        ("COUNTIF(A1:B1,\">=1/2/2020\")", number(0.0)),
    ] {
        assert_eq!(evaluate(&workbook, expr), expected, "{expr}");
    }
    // A date result is a date of the API, whatever the workbook stores.
    let date = CellValue::Date(api(2020, 1, 1));
    for expr in ["A1", "C1", "DATE(2020,1,1)", "WORKDAY(A1,0)", "IF(TRUE,A1)"] {
        assert_eq!(evaluate(&workbook, expr), date, "{expr}");
    }
}

#[test]
fn calculate_all_stores_serials_of_the_workbook() {
    let mut workbook = open(
        "<row r=\"1\"><c r=\"A1\" s=\"1\"><v>42369</v></c>\
         <c r=\"B1\" s=\"1\"><f>DATE(2020,1,1)</f></c>\
         <c r=\"C1\" s=\"1\"><f>EDATE(B1,1)</f><v>1</v></c>\
         <c r=\"D1\"><f>C1-A1</f></c>\
         <c r=\"E1\"><f>YEAR(C1)</f></c>\
         <c r=\"F1\" s=\"1\" t=\"d\"><f>NOT.KNOWN()</f><v>2020-01-01</v></c>\
         <c r=\"G1\"><f>F1-A1</f></c></row>",
    );
    workbook.calculate_all().unwrap();
    let date = CellValue::Date(api(2020, 1, 1));
    for (cell, expr, result) in [
        ("B1", "DATE(2020,1,1)", date.clone()),
        ("C1", "EDATE(B1,1)", CellValue::Date(api(2020, 2, 1))),
        ("D1", "C1-A1", CellValue::Number(31.0)),
        ("E1", "YEAR(C1)", CellValue::Number(2020.0)),
        ("F1", "NOT.KNOWN()", date),
        ("G1", "F1-A1", CellValue::Number(0.0)),
    ] {
        assert_eq!(value(&workbook, cell), formula(expr, result), "{cell}");
    }
    assert!(stored_cell(&mut workbook, "B1").ends_with("<v>42369</v>"));
    assert!(stored_cell(&mut workbook, "C1").ends_with("<v>42400</v>"));
}

#[test]
fn a_pivot_cache_holds_stored_serials() {
    let mut workbook = open(
        "<row r=\"1\"><c r=\"A1\" t=\"str\"><v>Name</v></c>\
         <c r=\"B1\" t=\"str\"><v>Day</v></c></row>\
         <row r=\"2\"><c r=\"A2\" t=\"str\"><v>North</v></c>\
         <c r=\"B2\" s=\"1\"><v>42369</v></c></row>",
    );
    workbook
        .add_pivot_table(&PivotTableConfig {
            name: "Days".to_string(),
            source_sheet: SHEET.to_string(),
            source_range: "A1:B2".to_string(),
            target_sheet: SHEET.to_string(),
            target_cell: "E1".to_string(),
            rows: vec![PivotField {
                name: "Name".to_string(),
            }],
            columns: Vec::new(),
            data: vec![PivotDataField {
                name: "Day".to_string(),
                function: AggregateFunction::Max,
                display_name: None,
            }],
        })
        .unwrap();
    let saved = workbook.save_to_buffer().unwrap();
    let cache: String = support::package::parts(&saved)
        .into_iter()
        .filter(|(path, _)| path.contains("pivotCache"))
        .map(|(_, content)| String::from_utf8(content).unwrap())
        .collect();
    assert!(cache.contains("42369"), "{cache}");
    assert!(!cache.contains("43831"), "{cache}");
}

#[test]
fn a_1900_workbook_keeps_its_serials() {
    let mut workbook = Workbook::open_from_buffer(&package(MIXED_ROW, false)).unwrap();
    assert_eq!(workbook.date_system(), DateSystem::V1900);
    assert_eq!(value(&workbook, "A1"), CellValue::Date(STORED_2020));
    assert_eq!(formatted(&workbook, "A1"), "2015-12-31");
    assert_eq!(evaluate(&workbook, "A1"), CellValue::Date(STORED_2020));
    let date = CellValue::Date(api(2020, 1, 1));
    workbook.set_cell_value(SHEET, "B2", date).unwrap();
    assert!(stored_cell(&mut workbook, "B2").ends_with("<v>43831</v>"));
}

#[test]
fn date_text_in_a_scalar_argument_is_a_serial_of_the_workbook() {
    let formulas = [
        "\"2024-01-02\"+0",
        "-(-\"2024-01-02\")",
        "SUM(\"2024-01-02\",0)",
        "VALUE(\"2024-01-02\")",
        "ABS(\"2024-01-02\")",
        "ROUNDUP(\"2024-01-02\",0)",
        "SMALL(A1:A1,\"2024-01-02\"-\"2024-01-01\")",
        "COMPLEX(\"2024-01-02\",0)+0",
        "SLN(\"2024-01-02\",0,1)",
        "ISODD(\"2024-01-02\")",
        "INDEX(A1:A2,\"1904-01-02\")",
        "ADDRESS(1,1,\"1904-01-02\")",
        "REPT(\"x\",\"1904-01-03\")",
        "YEAR(\"2024-01-02\")",
        "TEXT(\"2024-01-02\",\"yyyy-mm-dd\")",
        "WORKDAY(\"2024-01-02\",1)",
        "NETWORKDAYS(\"2024-01-02\",\"01/05/2024\")",
    ];
    let rows =
        "<row r=\"1\"><c r=\"A1\"><v>7</v></c></row><row r=\"2\"><c r=\"A2\"><v>8</v></c></row>";
    for (date1904, serial) in [(true, 43_831.0), (false, 45_293.0)] {
        let workbook = Workbook::open_from_buffer(&package(rows, date1904)).unwrap();
        // Text of a year in which only the 1904 system has such small serials.
        let (first, relative, twice) = if date1904 {
            (number(7.0), text("$A$1"), text("xx"))
        } else {
            (error("#REF!"), error("#VALUE!"), text(&"x".repeat(1464)))
        };
        let expected = [
            number(serial),
            number(serial),
            number(serial),
            number(serial),
            number(serial),
            number(serial),
            number(7.0),
            number(serial),
            number(serial),
            CellValue::Bool(true),
            first,
            relative,
            twice,
            number(2024.0),
            text("2024-01-02"),
            CellValue::Date(45_294.0),
            number(4.0),
        ];
        for (formula, expected) in formulas.iter().zip(expected) {
            assert_eq!(
                evaluate(&workbook, formula),
                expected,
                "{formula} {date1904}"
            );
        }
    }
}
