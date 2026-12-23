//! The date functions of `date_ext.rs`, WORKDAY, NETWORKDAYS, and the text that
//! spells dates and times against results that were measured in Excel 16.118 for
//! Mac.
//!
//! Results that depend on the computer or on the day are not among the cases:
//! Excel reads 1.5 as a date and refuses 12:30:15.5 on the computer of the
//! measurement, and "12: 2024-01-02" is a day of the current year. Nor are DAYS
//! and ISOWEEKNUM without their stored prefix, which are #NAME? in Excel.

mod support;

use sheetkit_core::cell::{CellValue, DateSystem};
use sheetkit_core::workbook::Workbook;

use support::excel::DataFile;
use support::package::{part_text, with_part};

/// The results of Excel.
const EXCEL: DataFile = DataFile {
    name: "date_ext.tsv",
    text: include_str!("data/excel/date_ext.tsv"),
};

/// The results of `formulas` in a workbook of `system`.
fn results(formulas: &[&str], system: DateSystem) -> Vec<CellValue> {
    let mut bytes = Workbook::new().save_to_buffer().unwrap();
    if system == DateSystem::V1904 {
        let xml = part_text(&bytes, "xl/workbook.xml");
        let dated = xml.replacen("<workbookPr ", "<workbookPr date1904=\"1\" ", 1);
        assert_ne!(dated, xml);
        bytes = with_part(&bytes, "xl/workbook.xml", dated);
    }
    let mut workbook = Workbook::open_from_buffer(&bytes).unwrap();
    assert_eq!(workbook.date_system(), system);
    for (row, formula) in (1..).zip(formulas) {
        workbook
            .set_cell_formula("Sheet1", &format!("A{row}"), formula)
            .unwrap();
    }
    workbook.calculate_all().unwrap();
    (1..)
        .zip(formulas)
        .map(|(row, formula)| {
            match workbook
                .get_cell_value("Sheet1", &format!("A{row}"))
                .unwrap()
            {
                CellValue::Formula {
                    result: Some(result),
                    ..
                } => *result,
                other => panic!("{formula} gives {other:?}"),
            }
        })
        .collect()
}

/// SheetKit keeps the results of the formulas that call OFFSET, which it does not
/// calculate.
#[test]
fn equals_excel() {
    EXCEL.check("cases", 1e-14);
}

#[test]
fn both_date_systems_give_the_same_calendar_dates() {
    let formulas = [
        "DAYS(DATE(2024,3,1),DATE(2020,2,29))",
        "DAYS(\"2024-03-01\",\"1904-01-01\")",
        "DAYS360(DATE(2023,2,28),DATE(2024,3,31))",
        "DAYS360(DATE(2023,2,28),DATE(2024,3,31),TRUE)",
        "ISOWEEKNUM(DATE(1904,1,1))",
        "ISOWEEKNUM(DATE(1904,1,4))",
        "ISOWEEKNUM(DATE(2021,1,3))",
        "ISOWEEKNUM(DATE(9999,12,31))",
        "NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,31),7,DATE(2024,1,2))",
        "NETWORKDAYS.INTL(\"2024-01-31\",\"2024-01-01\",\"1000001\",\"2024-01-02\")",
        "WORKDAY.INTL(DATE(2024,1,1),20,11,{\"2024-01-02\",\"2024-01-07\"})-DATE(2024,1,1)",
        "WORKDAY.INTL(DATE(2024,1,1),-20)-DATE(2024,1,1)",
        "WORKDAY.INTL(DATE(9999,12,30),1)-DATE(9999,12,31)",
        "WORKDAY.INTL(DATE(9999,12,31),1)",
        "TIMEVALUE(\"2024-01-02 18:00\")",
        "TIME(25,30,15)",
        "YEARFRAC(DATE(2023,2,28),DATE(2024,3,31))",
        "YEARFRAC(DATE(2023,2,28),DATE(2024,3,31),1)",
        "YEARFRAC(DATE(2023,2,28),DATE(2027,3,31),1)",
        "YEARFRAC(DATE(2023,2,28),DATE(2024,3,31),2)",
        "YEARFRAC(DATE(2023,2,28),DATE(2024,3,31),3)",
        "YEARFRAC(DATE(2023,2,28),DATE(2024,3,31),4)",
    ];
    let expected = results(&formulas, DateSystem::V1900);
    let actual = results(&formulas, DateSystem::V1904);
    for ((formula, expected), actual) in formulas.iter().zip(expected).zip(actual) {
        assert_eq!(actual, expected, "{formula}");
    }
}

#[test]
fn the_1904_calendar_begins_at_serial_0() {
    let number = CellValue::Number;
    let error = || CellValue::Error("#NUM!".to_string());
    let cases = [
        ("ISOWEEKNUM(0)", number(53.0)),
        ("DAYS(1,0)", number(1.0)),
        ("DAYS(0,-1)", error()),
        ("DAYS(2957003,0)", number(2_957_003.0)),
        ("DAYS(2957004,0)", error()),
        ("WORKDAY.INTL(3,-1)", number(0.0)),
        ("WORKDAY.INTL(0,-1)", error()),
        ("NETWORKDAYS.INTL(0,2)", number(1.0)),
    ];
    let formulas = cases.each_ref().map(|case| case.0);
    for (actual, (formula, expected)) in results(&formulas, DateSystem::V1904).iter().zip(&cases) {
        assert_eq!(actual, expected, "{formula}");
    }
}

/// A name for the list of holidays is a reference, so its Saturday counts when
/// the weekend has no Saturday.
#[test]
fn a_name_gives_the_holidays() {
    let mut workbook = Workbook::new();
    for (row, day) in (1..).zip([45_293.0, 45_297.0]) {
        workbook
            .set_cell_value("Sheet1", &format!("B{row}"), day)
            .unwrap();
    }
    workbook
        .set_defined_name("Holidays", "Sheet1!$B$1:$B$2", None, None)
        .unwrap();
    let cases = [
        ("NETWORKDAYS.INTL(45292,45303,11,Holidays)", 9.0),
        ("NETWORKDAYS.INTL(45292,45303,1,Holidays)", 9.0),
        ("NETWORKDAYS(45292,45303,Holidays)", 9.0),
        ("WORKDAY.INTL(45292,8,\"0000000\",Holidays)", 45_302.0),
    ];
    for (formula, expected) in cases {
        let result = workbook.evaluate_formula("Sheet1", formula).unwrap();
        let (CellValue::Number(actual) | CellValue::Date(actual)) = result else {
            panic!("{formula} gives {result:?}");
        };
        assert_eq!(actual, expected, "{formula}");
    }
}
